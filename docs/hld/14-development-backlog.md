# 14, Development backlog

Solo-developer build plan. Ordered by dependency, biased toward small,
incrementally-testable slices so something verifiable lands every few days.

## How to read this

- **Milestones (M1, M2, ...)**, each ends with a concrete, testable gate. Pause
  at any milestone boundary and the workspace is coherent.
- **Stories (F-001, F-002, ...)**, each sized for a solo dev. `S = 1d`,
  `M = 2-3d`, `L = 4-5d`, `XL = split me`.
- **Depends on**, hard dependencies. If unstated, the story can start as soon as
  its milestone begins.
- **Test gate**, the smallest test that proves the story works. Every story has
  exactly one. Nothing merges without it.
- `F-X###` marks cross-cutting work belonging to no milestone.

## Velocity assumption

### v1, as planned and as delivered

The v1 backlog was **162 stories**, roughly **408 developer-days**, forecast at
17 to 18 months solo. It delivered as **182 stories** across 43 sprints, the
extra 20 being cross-cutting `F-X###` work that no milestone predicted: an
external contribution, four releases, two dependency events and the defect
follow-ups each of those filed.

The forecast held at the story level and failed at the sprint level. Sprints
came in far under their estimates whenever a story arrived with its cause
already written up by the sprint that filed it, and the escalation record
carries the variance for each.

### Post-v1, M14 through M24

M14 through M22 delivered 72 non-spreadsheet stories. M23 and M24 add 71 Word
stories, roughly 331 developer-days, before the conditional 21-story M19
spreadsheet programme. Four S70 cross-cutting stories add roughly 12 days for
the confirmed Issue 67 closure and the three independently measured Issue 69
performance corrections.

F-X137 through F-X171 form a contribution and issue repair programme across
S76 through S85. The 2 October intake had 31 open PRs and 8 open issues.
Issue 264 joined on 2 October after that intake and is included in S84.
F-X172 through F-X174 address Issue 266's unified family release in S86.
The new tolerance, baseline, revision and accepted-view work continues after
the original S82 acceptance wave. These are cross-cutting stories, separate
from the 47 planned M24 feature stories. Their shared files and full issue
contracts require integrated gates at each sprint boundary.

M23 closes the five-document from-scratch business-document boundary. M24 then
classifies and closes the broader modern DOCX authoring surface before M19 may
begin. The spreadsheet programme remains a business decision and proceeds only
if F-184 confirms a material gap in the Rust ecosystem at S103.

The stopping and compression choices are:

- **Stop after M23.** S73 can generate the five private reference documents
  from `Document::new()` through public modeled APIs, with no base template,
  raw OOXML, or LibreOffice field-update pass.
- **Stop after M24.** S101 provides the complete modern DOCX authoring boundary.
  Every in-scope feature is authorable, readable, mutable, round-trip safe,
  rendered where applicable, and classified across the public bindings.
- **Archive M19 at its decision gate.** F-184 may still find that the advanced
  spreadsheet lifecycle no longer represents a material ecosystem gap.
- **Parallelise dependency-independent stories.** Each larger sprint contains
  explicit waves. The sprint boundary remains one integrated verification and
  review result.

---

## Milestone 1, Preparation and safety net (about 2 weeks)

**Goal**: rdocx behaves identically to today, but every future change is
measurable. Nothing has moved yet.

**Why first**: the extraction changes unit conversion and text-shaping inputs,
both of which alter output silently. Without a byte-level baseline, every later
step is unverifiable.

**End-of-milestone gate**: `cargo test --workspace` green, the hash harness
records a baseline that reproduces on a second machine, and `v0.4.1` is tagged.

### F-001, Deterministic font mode (M)
Add `FontManager::new_deterministic()` using bundled fonts only, bypassing
`load_system_fonts()` at `crates/rdocx-layout/src/font.rs:93`.
**Test gate**: rendering the same document twice with system fonts installed and
absent produces identical PNG bytes.

### F-002, rust-toolchain.toml (S)
Pin 1.97.1 with `rustfmt`, `clippy` and the `wasm32-unknown-unknown` target.
**Depends on**: none.
**Test gate**: `rustup show` reports the pinned channel in a clean clone, and
the MSRV job still pins 1.93 separately.

### F-003, Output-stability hash harness (L)
Digest each sample's `document.xml`, `styles.xml`, `numbering.xml` and page-one
PNG at 150 dpi in deterministic font mode. Store the baseline. Provide a
`--update` mode that requires an explicit reason string.
**Depends on**: F-001.
**Test gate**: the harness passes on an unmodified tree and fails when a
whitespace change is injected into a writer.

### F-004, Caladea licence and the false OFL claim (S)
Add `LICENSE-Caladea` plus NOTICE. Correct `bundled_fonts.rs:12`, which claims
all bundled fonts are SIL OFL when Caladea is Apache-2.0.
**Test gate**: a test asserts a licence file exists for every distinct font
family in `fonts/`.

### F-005, Fix the image counter (S)
`crates/rdocx/src/document.rs:135-138` counts matching parts instead of parsing
the maximum suffix.
**Test gate**: `next_image_name_uses_the_highest_existing_index_not_the_part_count`,
asserting `image1` + `image5` yields `image6`, and `image1,2,4` yields `image5`.

### F-006, Fix the JPEG standalone-marker walk (S)
`crates/rdocx-pdf/src/image.rs:51` treats every marker as length-bearing.
**Test gate**: a JPEG with an `RST` marker before the `SOF` still reports correct
dimensions, and a truncation loop over the file panics nowhere.

### F-007, Resolve core properties through the relationship (S)
Replace the hardcoded `/docProps/core.xml` lookup with
`rel_types::CORE_PROPERTIES`.
**Test gate**: a package storing core properties at a non-standard path round-trips
with its metadata intact.

### F-008, Non-consuming setter twins (M)
Add `set_*` siblings for every consuming builder in `paragraph.rs`, `run.rs`,
`table.rs`, with the builders delegating.
**Test gate**:
`doc.paragraph_mut(0).unwrap().add_run("text").set_bold(true)` compiles and has
the same effect as the builder form.

### F-009, Cache the layout result (M)
Separate `Mutex<Option<Arc<LayoutResult>>>` caches for normal and deterministic
font modes on `Document`, invalidated before public mutation and mutable access,
plus a cloned `layout_page` entry point. Caller-supplied font layouts remain
uncached.
**Test gate**: rendering all pages of a 20-page document performs exactly one
layout, asserted with a counter.

### F-010, Reserve crate names (S)
Publish `0.0.0` placeholders for every `oxml-*` and `rpptx*` name.
**Test gate**: `cargo info` resolves each name.

### F-011, Pin unit truncation behaviour (S)
Tests locking the current `as i64` truncation in every `Length`, `Twips` and
`Emu` constructor, before anyone changes it to rounding.
**Test gate**: the pinning tests, which must fail if truncation becomes rounding.

### F-012, Tag v0.4.1 (S)
A known-good published state immediately before the churn.
**Depends on**: F-003 through F-011.
**Test gate**: the release tag builds and publishes from a clean clone.

---

## Milestone 2, Shared infrastructure extraction (about 2 weeks)

**Goal**: `oxml-core` and `oxml-opc` exist as isolated staged crates, and no
released rdocx dependency or behaviour changes.

**End-of-milestone gate**: hash harness unchanged, and `OpcPackage` opens a real
`.pptx` in a test.

### F-013, Create oxml-core (M)
Copy `units.rs`, `raw_xml.rs`, `xml_text.rs`, the generic half of
`namespace.rs`, `core_properties.rs`, `error.rs`, plus
`crates/rdocx/src/length.rs`. Leave released rdocx consumers unchanged. Make
`xml_text` public. Consolidate the duplicate `local_name` and `get_attr`
helpers in the staged crate.
**Test gate**: the moved tests pass unchanged in their new crate.

### F-014, New unit types (M)
`Centipoints`, `Angle` in 60000ths of a degree, `Percent1000`, `Length::mm`.
**Depends on**: F-013.
**Test gate**: round-trip assertions including `Angle::from_degrees(90.0).0 == 5_400_000`.

### F-015, rdocx-oxml becomes a facade (S)
`rdocx-oxml` re-exports the shared modules, error surface and namespace helpers
from published `oxml-core` 0.1.2. Existing public paths and all internal call
sites remain source compatible. `Cargo.lock` records the one-way dependency.
**Depends on**: F-013, F-X005.
**Test gate**: the crate-local diff changes only `lib.rs`, `namespace.rs` and
`Cargo.toml` plus five deletions. The workspace tests and hash harness pass.

### F-016, Length re-export (S)
Delete `crates/rdocx/src/length.rs`, re-export from `oxml-core`.
**Depends on**: F-013, F-X005.
**Test gate**: workspace compiles with no call-site changes.

### F-017, App and custom properties (M)
`AppProperties` as a union struct with `Option` fields, plus `CustomProperties`.
Neither exists today.
**Depends on**: F-013.
**Test gate**: a Word `app.xml` and a PowerPoint `app.xml` each parse, leave the
other format's fields `None`, and round-trip without emitting them.

### F-018, Create oxml-opc (M)
Copy `rdocx-opc` into an isolated staged crate. Replace `new_docx` with
`with_main_part` and `ContentTypes::minimal` without changing `rdocx-opc`.
**Test gate**: the 11 moved tests pass, with the two docx-specific ones rebuilt
on a local fixture helper.

### F-019, PresentationML relationship and content types (S)
Add the package-namespace, extended and custom property, and PresentationML
constants, plus a `content_types` constants module.
**Depends on**: F-018.
**Test gate**: a table test asserting every constant is unique and well-formed.

### F-020, oxml-opc reads a pptx (M)
A pptx-shaped package fixture built in code: package rels to `presentation.xml`,
slide rels to `slide1.xml`, a layout one directory up.
**Depends on**: F-019.
**Test gate**: `main_document_part()` resolves `/ppt/presentation.xml`, and
`resolve_rel_target("/ppt/slides/slide1.xml", "../slideLayouts/slideLayout1.xml")`
resolves correctly.

### F-021, Zip-slip hardening tests (S)
Part names escaping the package root, and absolute-path entries.
**Depends on**: F-018.
**Test gate**: `../../etc/passwd` is clamped to the root, and an absolute entry is
normalised.

### F-022, rdocx-opc deprecation shim (S)
`pub use oxml_opc::*` with a deprecation note, description updated, consumers
flipped to `oxml_opc` directly.
**Depends on**: F-018, F-X005.
**Test gate**: workspace compiles, and `rdocx::Error::Opc` wraps the new type.

---

## Milestone 3, Media (about 1 week)

**Goal**: one isolated staged crate owns everything about an image byte string.

**End-of-milestone gate**: the staged crate passes its tests and the hash
harness remains unchanged. F-027 later proves sniffed content types with a
focused package regression.

### F-023, oxml-media format sniffing (M)
`ImageFormat::sniff`, `from_extension`, `extension`, `content_type`, `resolve`.
**Test gate**: every supported format sniffs from magic bytes, and a `.png` that
is really a JPEG resolves to JPEG.

### F-024, Image probing and DPI (L)
`probe() -> ImageInfo` for PNG, JPEG, GIF, BMP and WebP, including `pHYs` units
0 and 1, JFIF density units 1 and 2, EXIF before the SOF, and progressive JPEG.
**Depends on**: F-023.
**Test gate**: dimension and DPI assertions per format, plus a truncation loop
`for n in 0..data.len()` that panics nowhere.

### F-025, MediaNamer (S)
`scan` parses the maximum existing suffix rather than counting.
**Test gate**: the naming assertions from F-005, now in the shared crate.

### F-026, native_size with explicit DPI (S)
`native_size(default_dpi) -> Option<NativeSize>` returns dependency-free EMU
dimensions. Declared finite positive DPI wins per axis, otherwise the explicit
caller default applies. Conversion truncates toward zero, and an invalid
effective DPI returns `None`. Callers use 72 for python-docx parity against
Word's 96.
**Depends on**: F-024.
**Test gate**: a 96 dpi PNG probed at `default_dpi = 72` yields the expected EMU.

### F-027, rdocx adopts oxml-media (M)
`rdocx::Document` uses `MediaNamer` for scanned collision-free allocation and
shared byte-first format resolution for package metadata, HTML, and layout
inputs. The facade has no local image numbering, extension, or MIME helper.
**Depends on**: F-023, F-025, F-X005.
**Test gate**: a mislabelled image is stored with its sniffed extension and
content type, naming remains collision-safe, and the hash harness is unchanged.

### F-028, add_picture_auto (S)
`Document::add_picture_auto` probes and sizes image bytes at a 72 DPI caller
default before mutation, converts the shared EMU dimensions with `Length::emu`,
and delegates successful insertion to the existing `add_picture` path. This is
an additive API, so the explicit-size signature and its existing callers stay
unchanged. Unavailable dimensions return a typed error carrying the filename
without adding a part, relationship, drawing, or paragraph.
**Depends on**: F-026, F-027.
**Test gate**: a picture added with no explicit size has exact 72 DPI EMU
dimensions before and after round-trip, while unavailable dimensions fail
atomically.

---

## Milestone 4, Layout primitives (about 2 weeks)

**Goal**: the format-neutral layout types live in `oxml-layout` and can express
a rotated, clipped, gradient-filled shape.

**End-of-milestone gate**: hash harness unchanged. This is the milestone where
that matters most.

### F-029, Create oxml-layout (M)
Copy `output.rs`, `font.rs`, `bundled_fonts.rs` and `fonts/`, `error.rs` into an
isolated staged crate. Move `FontFile` within that staged implementation and
leave `rdocx-layout` unchanged.
**Test gate**: the copied tests pass in `oxml-layout`, and the existing
`Document::load_fonts_from_dir` remains unchanged.

### F-030, Decouple line.rs (L)
In staged `oxml-layout`, replace the four docx imports with `TabStop`, `Align`,
`TabAlign`, `Underline` and `LineSpacing`. Add `wrap: bool`. The rdocx-side
converter waits for the deferred consumer cutover.
**Depends on**: F-029.
**Test gate**: `line.rs`'s 11 tests rewritten on the new types pass, and the hash
harness is unchanged.

### F-031, Transform (M)
The 2x3 affine, `rotate_about`, `then`, `apply`, `is_identity`,
`transform_rect_bbox`.
**Depends on**: F-029.
**Test gate**: composition order matches the PDF `cm` operator, verified against
a hand-computed matrix.

### F-032, Path and PathCommand (M)
Four command variants, fill rule, `bounds()` documented as conservative
control-point bounds, plus `rect`, `round_rect` and `ellipse` constructors.
**Depends on**: F-029.
**Test gate**: an ellipse path's bounds contain the ellipse and lie within its
control hull.

### F-033, Paint and Stroke (M)
Solid, linear, radial and tile paints. Stroke width, cap, join and dash.
**Depends on**: F-032, F-036.
**Test gate**: a single-stop gradient degrades to solid at construction time.

### F-034, Path and Group arms (M)
Add both `PositionedElement` variants, `PageFrame::background`,
`LayoutResult::diagnostics`, and `#[non_exhaustive]` on `PositionedElement`,
`Effect`, `PageFrame` and `LayoutResult`, with constructors on the two structs.
**Depends on**: F-031, F-033.
**Test gate**: the staged `oxml-layout` construction sites compile, and the hash
harness is unchanged.

### F-035, The walk helper (S)
`walk(elements, &mut f)` flattening groups and accumulating the transform.
**Depends on**: F-034.
**Test gate**: a three-deep nested group yields every leaf exactly once with the
correct accumulated transform.

### F-036, MediaId (S)
Content-addressed media handles replacing `embed_id` as the renderer's key.
**Depends on**: F-029.
**Test gate**: the same image bytes inserted twice produce one `MediaId`.

---

## Milestone 5, PDF backend (about 2 weeks)

**Goal**: staged `oxml-pdf` renders rotated, clipped, gradient-filled paths and
nested groups. Released rdocx keeps its dependency graph and publication state,
with only the F-039 global CTM source change mirrored into `rdocx-pdf` before
the F-046 cutover.

**End-of-milestone gate**: golden-PNG diffs of the whole sample corpus show zero
pixel changes.

### F-037, Create oxml-pdf (S)
Copy `rdocx-pdf` into an isolated staged `oxml-pdf`, rewire the copy to
`oxml-layout` and `oxml-media`, and delete duplicated header parsers from the
copy. Leave the `rdocx-pdf` dependency cutover and publication until F-046.
F-039 is the only approved mirrored source change before that cutover.
**Depends on**: F-029, F-024.
**Test gate**: the eight moved tests pass.

### F-038, Golden-PNG harness (M)
Render the sample corpus to PNG and compare pixels. Distinct from the hash
harness, and specifically for F-039.
**Depends on**: F-037, F-001.
**Test gate**: passes on an unmodified tree, fails on an injected one-pixel offset.

### F-039, Global CTM flip (L)
Replace the per-element Y flip with one `q 1 0 0 -1 0 H cm`. Text `Tm` becomes
`[1 0 0 -1 x y]`, images `cm [w 0 0 -h x y+h]`.
**Depends on**: F-038.
**Test gate**: the old manifest differs only at the four declared Poppler
26.01.0 antialias pixels in `invoice` and `quote`, then all seven buffers match
the reviewed manifest exactly.

### F-040, Group rendering (M)
`q`, `cm`, optional clip via `W n`, optional `/ExtGState` for opacity, recurse,
`Q`. Effects and raster group support remain owned by later renderer work.
**Depends on**: F-039.
**Test gate**: `q`/`Q` counts balance in the content stream for a three-deep
nesting.

### F-041, Path rendering (M)
`m`, `l`, `c`, `h` then `f`, `f*`, `S`, `B` or `B*`. Stroke state via `w`, `J`,
`j`, `M`, `d`. This story renders solid paint components. Gradient shading
dictionaries remain owned by F-043.
**Depends on**: F-039.
**Test gate**: fill-only emits `f`, stroke-only `S`, both `B`.

### F-042, Rewrite the three collection passes on walk (M)
Font subsetting, XObject registration and link annotations use `walk`.
Depth-first leaf ordinals align resources with recursive emission, and link
rectangles apply the accumulated group transform.
**Depends on**: F-035, F-040.
**Test gate**: three tests, one per pass, each with the target nested inside a
group. This is the R3 regression gate.

### F-043, Gradient shading dictionaries (L)
Type 2 axial and type 3 radial, with a type 3 stitching function over type 2
exponentials, deterministic occurrence names, page-local pattern resources,
and an accumulated `/Matrix` so gradients rotate with their shape. Fill and
stroke pattern operators preserve the supported solid half of mixed paint.
**Depends on**: F-041.
**Test gate**: a rotated linear gradient renders with its axis rotated, asserted
on sampled raster pixels at 72 dpi with Poppler 26.01.0.

### F-044, ExtGState alpha (S)
One document-wide state per distinct normalized alpha, with page-local resource
references. Differing fill and stroke alpha paint the path in two operations.
**Depends on**: F-039.
**Test gate**: a 50 percent alpha fill over white rasterises to the midpoint colour.

### F-045, Rasteriser: groups, paths, gradients, dashes, background (L)
The raster backend recursively composes group transforms, intersects clip
masks, composites group opacity, translates path geometry and paint to
tiny-skia, honours line and path dashes, and paints supported page backgrounds.
**Depends on**: F-040, F-041, F-043.
**Test gate**: a rotated rectangle at 72 dpi has a filled interior pixel and an
empty corner, and a dashed line has gaps.

---

## Milestone 6, shared publication and rdocx cutover (after PowerPoint development)

**Goal**: after PowerPoint development is complete, the shared crates are
published through an approved release plan and rdocx moves onto them.

**End-of-milestone gate**: `cargo publish --dry-run` passes for every crate and
the `.crate` sizes are under the limit.

### F-046, rdocx layout and PDF cutover (M)
Move `rdocx-layout` onto the published `oxml-layout` types through its retained
flow-model facade, add the `rdocx-pdf` deprecation shim over published
`oxml-pdf`, and install the rdocx-side conversion boundary deferred from F-030.
**Depends on**: F-030, F-037, F-047 through F-050, F-X005.
**Test gate**: the workspace compiles, `rdocx::Error::Layout` wraps the new
type, and the hash harness is unchanged.

### F-047, Packaging include and size gate (M)
`include` on `oxml-layout`, drop `--no-verify`, assert `.crate` size in CI.
**Depends on**: F-037.
**Test gate**: `cargo package --list` contains every TTF and the licence files,
and the archive is under 10 MiB.

### F-048, Automate split-family release preparation (M)
Add `cargo-release` preparation for the stable and incubating tag namespaces.
**Test gate**: a dry-run bump of the workspace version updates
`[workspace.package]` and every `[workspace.dependencies]` pin, and touches no
README prose.

### F-049, Extend publish.yml to the extracted workspace (M)
Publish the expanded dependency graph and support both release tag namespaces.
**Depends on**: F-048.
**Test gate**: a dry-run publish of the full workspace succeeds in dependency
order.

### F-050, CI matrix additions (S)
`--no-default-features` for `oxml-layout`, the wasm check job, the prose gate.
**Test gate**: all new jobs pass on a clean tree.

### F-051, CHANGELOG and migration notes (S)
Document the crate moves, the deprecations, and the eventual breaking cutover.
**Depends on**: F-015, F-016, F-022, F-027, F-028, F-046, F-X005.
**Test gate**: every renamed crate is named in the CHANGELOG with its replacement.

---

## Milestone 7, DrawingML (about 4 weeks)

**Goal**: `oxml-drawing` models enough of the `a:` namespace to describe any
shape a business deck contains.

**End-of-milestone gate**: every `a:txBody` and `a:spPr` in the deck corpus
parses, serialises and reparses to a structurally equal value. F-067 executes
this carried gate at S16 entry after it creates the external corpus harness.

### F-052, Create oxml-drawing and namespace constants (S)
**Test gate**: crate compiles, namespace URIs match the spec.

### F-053, OrderedRawChildren (M)
The schema child-order helper that keeps unmodelled siblings in their slots.
**Test gate**: an element with a modelled child between two unmodelled ones
round-trips with all three in the original order.

### F-054, Colour choices (M)
`a:srgbClr`, `a:schemeClr`, `a:sysClr`, `a:prstClr`.
**Test gate**: each form parses and round-trips.

### F-055, The colour transform stack (L)
All transforms, applied in document order, with RGB-to-HSL conversion and
linear-gamma tint and shade per ECMA-376 20.1.2.3.
**Depends on**: F-054, F-014.
**Test gate**: a table of 40 (theme colour, transform) pairs sampled from real
PowerPoint renders resolves to exact RGB.

### F-056, Colour map resolution (M)
`p:clrMap` and `p:clrMapOvr` applied before the theme lookup.
**Depends on**: F-055.
**Test gate**: a dark master inverting `bg1` and `tx1` resolves correctly.

### F-057, a:xfrm (M)
Offset, extent, child offset and extent, rotation, flips.
**Test gate**: a nested group transform composes to the hand-computed matrix.

### F-058, Guide evaluator (L)
The full `GuideOp` set, the seeded environment, adjust values, and `a:arcTo`
flattened to cubics.
**Depends on**: F-014.
**Test gate**: a hand-written `custGeom` with guides produces the expected path
coordinates.

### F-059, a:custGeom (M)
Path lists, adjust value lists, guide lists, the text rectangle.
**Depends on**: F-058.
**Test gate**: a corpus `custGeom` shape round-trips and evaluates to a closed path.

### F-060, Fills (L)
`a:noFill`, `a:solidFill`, `a:gradFill` with linear and path variants,
`a:pattFill`, `a:blipFill` with stretch, tile and `a:srcRect`.
**Depends on**: F-054.
**Test gate**: each fill form round-trips, and a gradient's stops are ordered.

### F-061, Lines (M)
`a:ln` with width, dash presets, cap, join, head and tail ends.
**Depends on**: F-054.
**Test gate**: every `ST_PresetLineDashVal` maps to a dash array.

### F-062, Effects (S)
`a:effectLst` with outer shadow modelled, everything else preserved.
**Test gate**: a shape with a glow round-trips with the glow intact as raw XML.

### F-063, Shape properties and style references (M)
`a:spPr`, and `a:lnRef` / `a:fillRef` / `a:effectRef` / `a:fontRef` including the
`idx > 1000` background-fill rule.
**Depends on**: F-060, F-061.
**Test gate**: `fillRef@idx = 1001` resolves to background fill style 1.

### F-064, DrawingML text model (XL, split at implementation)
`a:txBody`, `a:bodyPr`, `a:lstStyle` with nine levels, `a:p`, `a:pPr`, `a:r`,
`a:rPr`, `a:t`, `a:fld`, `a:br`, and the bullet family.
**Depends on**: F-053.
**Test gate**: every `a:txBody` in the corpus round-trips structurally, and
`a:t` whitespace survives via `xml:space`.

F-064 is split into the four implementation stories below. The parent closes
only after every child closes.

### F-064a, Text body properties and shell (M)
`a:txBody` ownership and `a:bodyPr` insets, anchoring, wrapping, vertical
direction, and autofit forms.
**Depends on**: F-053.
**Test gate**: every `a:bodyPr` autofit form round-trips in schema order with
unmodelled children preserved.

### F-064b, Text paragraphs and runs (L)
`a:p`, `a:pPr`, `a:r`, `a:rPr`, `a:t`, `a:fld`, and `a:br`, including the
DrawingML centipoint and percentage conventions.
**Depends on**: F-064a.
**Test gate**: leading and trailing `a:t` whitespace survives a structural
round-trip through `xml:space="preserve"`.

### F-064c, Text bullets (S)
`a:buChar`, `a:buAutoNum`, `a:buNone`, `a:buFont`, `a:buSzPct`, `a:buSzPts`,
and `a:buClr` on paragraph properties.
**Depends on**: F-064b.
**Test gate**: every modelled bullet form round-trips with colour, font, and
size children in schema order.

### F-064d, Nine-level list styles (M)
`a:lstStyle` with nine level-specific paragraph property slots, completing the
modelled `a:txBody` hierarchy.
**Depends on**: F-064b, F-064c.
**Test gate**: a schema-valid `a:txBody` fixture using all nine list levels
serialises, reparses, and remains structurally equal.

### F-065, Theme read and write (L)
`CT_OfficeStyleSheet` including `a:fmtScheme`, plus `office_default()`.
**Depends on**: F-060, F-061.
**Test gate**: the Office theme generated by PowerPoint 16.104 build
16.104.25121423 round-trips structurally, and `office_default()` produces a
theme that the same pinned build opens without repair.

### F-066, The rdocx Theme adapter (S)
`impl From<&CT_OfficeStyleSheet> for rdocx_oxml::theme::Theme`, leaving the Word
tint and shade path untouched.
**Depends on**: F-065.
**Test gate**: the hash harness is unchanged.

---

## Milestone 8, PresentationML (about 4 weeks)

**Goal**: open any deck in the corpus, model what will be rendered, preserve the
rest verbatim, and save it byte-comparably.

**End-of-milestone gate**: all 50 corpus decks round-trip, and every one opens in
PowerPoint without a repair prompt.

### F-067, Create rpptx-oxml and the corpus harness (M)
Crate skeleton, corpus fetch script, and a raw open-and-save test treating every
part as opaque. Once the corpus is present, execute the carried M7 DrawingML
structural gate before beginning M8 model work.
**Test gate**: the carried M7 DrawingML gate passes, and all 50 decks round-trip
byte-identically with no XML modelling.

### F-068, presentation.xml (M)
`CT_Presentation`, `p:sldSz`, `p:notesSz`, `p:sldIdLst`, `p:sldMasterIdLst`,
`p:defaultTextStyle`.
**Test gate**: every corpus deck's presentation part round-trips.

### F-069, Slide, layout and master parts (L)
`CT_Slide`, `CT_SlideLayout`, `CT_SlideMaster`, `p:cSld`, `p:clrMap`,
`p:clrMapOvr`, `p:txStyles`.
**Depends on**: F-064.
**Test gate**: every corpus slide, layout and master round-trips structurally.

### F-070, The shape tree (L)
`p:spTree`, `p:nvGrpSpPr`, `p:grpSpPr`, and the six-variant child union.
**Depends on**: F-063.
**Test gate**: a deck with nested groups round-trips with tree shape preserved.

### F-071, Placeholders (M)
`p:ph`, `PhType`, `PlaceholderKey` and its matching rule.
**Depends on**: F-070.
**Test gate**: matching by idx, by type, absent type defaulting to body, and both
equivalence classes.

### F-072, Pictures (M)
`p:pic`, `p:blipFill`, `a:srcRect` crop.
**Depends on**: F-060.
**Test gate**: a cropped picture round-trips with its crop rectangle.

### F-073, Graphic frames (M)
`p:graphicFrame` and the `a:graphicData` uri dispatch for tables, charts,
SmartArt and OLE.
**Depends on**: F-070.
**Test gate**: each payload kind is recognised and its unmodelled forms preserved.

### F-074, DrawingML tables (L)
`a:tbl`, `a:tblPr`, `a:tblGrid`, `a:tr`, `a:tc`, merges and banding flags.
**Depends on**: F-064.
**Test gate**: a table with merged cells round-trips with merge origins intact.

### F-075, Connectors (S)
`p:cxnSp` with start and end connections.
**Test gate**: a corpus connector round-trips.

### F-076, mc:AlternateContent (M)
Preserved verbatim, with the fallback branch selected for rendering.
**Depends on**: F-070.
**Test gate**: a deck with `AlternateContent` round-trips byte-identically in that
subtree.

### F-077, Notes slides and notes master (M)
**Depends on**: F-069.
**Test gate**: notes text extracts, and a deck with notes round-trips.

### F-078, relmap rewrite_rel_ids (M)
**Depends on**: F-067.
**Test gate**: a preserved blob containing `r:embed`, `r:link` and `r:dm` has all
three rewritten, and everything else is byte-identical.

### F-079, The rpptx read facade (L)
`Presentation::open`, `from_bytes`, `to_bytes`, `slides`, `text`, plus the
`*Ref` handle types and shape iteration.
**Depends on**: F-069, F-070.
**Test gate**: a `dump_deck` example printing every slide's shapes and text
matches python-pptx's output on the corpus.

### F-080, Modelled round-trip gate (M)
Parse, serialise, reparse, compare structurally, plus part-by-part byte
comparison of the saved package.
**Depends on**: F-079.
**Test gate**: all 50 decks pass, and each opens in PowerPoint without repair.

---

## Milestone 9, Inheritance resolver (about 2 weeks)

**Goal**: a `ResolvedSlide` in which every inherited and theme-derived value is
already concrete.

**End-of-milestone gate**: the contract is frozen and published to the render
track.

### F-081, ResolveCtx skeleton and placeholder chain (M)
**Depends on**: F-071.
**Test gate**: a slide placeholder resolves to its layout and master counterparts.

### F-082, Effective transform and body properties (M)
**Depends on**: F-081, F-057.
**Test gate**: a slide placeholder with no `a:xfrm` inherits the layout's position.

### F-083, The seven-step list style merge (L)
**Depends on**: F-081, F-064.
**Test gate**: a run inheriting from `p:defaultTextStyle` through five
intermediate levels resolves to the expected size and typeface.

### F-084, Format scheme reference resolution (M)
Including `phClr` substitution and the `idx > 1000` rule.
**Depends on**: F-063, F-065.
**Test gate**: a shape with `p:style` resolves to the theme's fill with its own
colour substituted.

### F-085, Typeface resolution (S)
`+mn-lt`, `+mj-lt`, `+mn-ea`, `+mn-cs` and per-script overrides.
**Depends on**: F-065.
**Test gate**: `+mn-lt` resolves to the theme's minor Latin typeface.

### F-086, Draw order and the flattener (L)
Background resolution, the master and layout non-placeholder passes,
`showMasterSp`, the placeholder suppression rules, and latent placeholder
handling.
**Depends on**: F-081.
**Test gate**: a rendered slide contains no "Click to edit Master title style",
and a master logo appears exactly once.

### F-087, ResolvedSlide contract (M)
The full type set, frozen and documented.
**Depends on**: F-082 through F-086.
**Test gate**: a corpus slide resolves with no unresolved theme references
remaining anywhere in the output.

### F-088, Visual differential tests (M)
Decks whose correct appearance can be eyeballed, plus the 40-pair colour table.
**Depends on**: F-087.
**Test gate**: the colour table resolves exactly, and the differential decks are
reviewed once manually.

---

## Milestone 10, Renderer (about 4 weeks)

**Goal**: a deck renders to PDF and PNG at the quality bar in
`02-scope-and-non-goals.md`.

**End-of-milestone gate**: the pinned 50-deck SSIM harness renders every slide
without panic, missing output, dimension mismatch, or a dropped bounded shape,
retains the 0.95 SSIM on 80 percent trend result, and has an accepted native
PowerPoint representative review.

### F-089, Resolve the preset geometry licensing question (S)
Settle Q1 from `13-risks-and-open-questions.md` before writing the generator.
**Test gate**: a written decision recorded in the HLD with its licence basis.

### F-090, Preset table generator (L)
`tools/gen-presets/` emitting a checked-in generated file.
**Depends on**: F-089, F-058.
**Test gate**: the generated table covers every preset name in the corpus, and
the file regenerates byte-identically.

### F-091, Preset evaluation and fallback (M)
**Depends on**: F-090.
**Test gate**: an unknown preset emits its bounding box, keeps its text, and
records a diagnostic.

### F-092, rpptx-render skeleton and RenderInput (M)
`RelScopes`, `SlideBundle`, media resolution to `MediaId`.
**Depends on**: F-087, F-036.
**Test gate**: a slide, layout and master each using `rId2` for different targets
all resolve correctly.

### F-093, Shape geometry, fills and lines (L)
**Depends on**: F-091, F-092.
**Test gate**: a slide of solid, gradient and outlined shapes rasterises with
correct colours at sampled pixels.

### F-094, Rotation, flips and groups (M)
**Depends on**: F-093, F-031.
**Test gate**: a rotated shape's corners land at hand-computed coordinates.

### F-095, Arrowheads (S)
Lowered into filled paths.
**Depends on**: F-093.
**Test gate**: a line with a triangular tail end emits an extra filled path.

### F-096, Pictures with crop and tile (M)
**Depends on**: F-092, F-072.
**Test gate**: a cropped picture renders only its crop region.

### F-097, Backgrounds (S)
**Depends on**: F-086.
**Test gate**: a slide inheriting a master gradient background renders it.

### F-098, Shape text layout (XL, split at implementation)
`bodyPr`, insets, anchoring, wrap, the content box from the preset text
rectangle.
**Depends on**: F-083, F-030.
**Test gate**: text anchored bottom-centre in an inset box lands at the computed
baseline.

F-098 is implemented through the four stories below. F-098a owns content-box
geometry, F-098b owns shaped inline resolution, F-098c owns line stacking, and
F-098d owns horizontal and vertical anchoring. The parent is complete only when
all four child gates pass together in deterministic font mode.

### F-098a, Text content box (M)
Use the preset or custom geometry text rectangle, falling back to the shape
bounds, then apply the resolved body insets without producing negative extents.
**Depends on**: F-083, F-030.
**Test gate**: a preset text rectangle minus four unequal insets produces the
hand-computed content box.

### F-098b, Paragraph inline resolution (L)
Resolve concrete run style into shaped inline items and preserve explicit line
breaks without introducing a second text model.
**Depends on**: F-098a.
**Test gate**: resolved text runs emit glyph items with the expected font size,
colour, style, and explicit break boundaries.

### F-098c, Line stacking (M)
Break paragraphs against the content width, apply paragraph indents and spacing,
and stack their lines in shape-local coordinates.
**Depends on**: F-098b.
**Test gate**: wrapped paragraphs stack at hand-computed baselines while
`wrap="none"` breaks only at explicit line breaks.

### F-098d, Text anchoring (S)
Lower stacked line items to glyph runs, apply horizontal paragraph alignment,
and place the complete block through the resolved vertical anchor.
**Depends on**: F-098c.
**Test gate**: text anchored bottom-centre in an inset box lands at the computed
baseline.

### F-099, Bullets (M)
Character, auto-number with the eight common schemes, none, size, colour, and
the Wingdings codepoint table.
**Depends on**: F-098d.
**Test gate**: a Wingdings `F0B7` bullet renders as a visible bullet glyph, not
a missing-glyph box.

### F-100, Autofit (M)
Stored `normAutofit` applied verbatim, `spAutoFit` trusted, `noAutofit`
overflowing without clipping, and the 2.5 percent ladder for the bare case.
**Depends on**: F-098d.
**Test gate**: a stored `fontScale` of 62500 renders at exactly 62.5 percent.

### F-101, Vertical text (S)
Transposed layout wrapped in a rotated group, with `eaVert` degrading.
**Depends on**: F-098d.
**Test gate**: vertical text renders rotated and records a diagnostic for `eaVert`.

### F-102, Table rendering (L)
**Depends on**: F-074, F-098.
**Test gate**: a banded table with merged cells renders with correct fills and no
duplicated borders.

### F-103, Hyperlinks, fields and diagnostics (M)
Link annotations, slide-number fields reusing the existing field machinery, and
the diagnostic surface.
**Depends on**: F-092.
**Test gate**: a slide-number field renders the correct number and a hyperlink
emits an annotation.

### F-104, SSIM fidelity harness (L)
Corpus renders compared with LibreOffice.
**Depends on**: F-102.
**Test gate**: all pinned corpus slides render without panic, missing output,
dimension mismatch, or a dropped bounded shape. The harness records 0.95 SSIM
on 80 percent as a trend, and the native PowerPoint representative review is
accepted.

---

## Milestone 11, Write API (about 3 weeks)

**Goal**: build and edit decks, and produce files PowerPoint accepts.

**End-of-milestone gate**: a generated 10-slide deck opens clean in PowerPoint,
Keynote, Google Slides and LibreOffice.

### F-105, Bundled default.pptx (M)
The 16:9 template with one master, eleven layouts, a full theme, and zero slides.
**Depends on**: F-065.
**Test gate**: `Presentation::new()` produces a deck PowerPoint opens without
repair.

### F-106, ShapeIdAllocator and MediaStore (M)
Tree-wide id scanning, and content-hash media deduplication.
**Depends on**: F-070, F-036.
**Test gate**: ids are unique across nested groups and `AlternateContent`, and the
same image inserted twice creates one part.

### F-107, add_slide (L)
The nine-step synthesise recipe.
**Depends on**: F-105, F-106.
**Test gate**: a deck with three added slides opens without repair, and every
`p:sldId/@id` is at least 256 and unique.

### F-108, validate() (M)
Every `ValidationIssue` variant, run under `debug_assertions` before save.
**Depends on**: F-107.
**Test gate**: one deliberately corrupted deck per variant is detected, and the
whole corpus validates clean.

### F-109, Shape mutation facade (L)
Position, size, rotation, name, fill, line, adjust values.
**Depends on**: F-079.
**Test gate**: every setter round-trips through save and reload.

### F-110, add_textbox, add_shape, add_connector, add_group_shape (M)
**Depends on**: F-109.
**Test gate**: each produces a shape PowerPoint opens without repair.

### F-111, add_picture (M)
Owning-facade picture insertion uses 72-DPI native sizing, truncating one-axis
aspect inference, package-wide media deduplication, and slide-scoped image
relationships. Every fallible operation completes before package or shape-tree
state is committed.
**Depends on**: F-106, F-026.
**Test gate**: a picture added with no explicit size uses its native dimensions.

### F-112, Text frame mutation (L)
Text frame, paragraphs, runs, font properties, bullets.
**Depends on**: F-109.
**Test gate**: setting text on a placeholder round-trips and renders.

### F-113, Table facade (L)
`add_table`, cells, merge and split, banding, column widths.
**Depends on**: F-074, F-109.
**Test gate**: merge then split restores the original grid.

### F-114, remove_slide, move_slide, duplicate_slide (M)
Including deep copy through `rewrite_rel_ids` and media transfer.
**Depends on**: F-078, F-107.
**Test gate**: a duplicated slide's images resolve to the new slide's own
relationships.

### F-115, Slide and presentation properties (S)
Slide size, background, hidden flag, core properties, `save_as_show`.
**Depends on**: F-017.
**Test gate**: each property round-trips.

### F-116, Cross-viewer acceptance (M)
**Depends on**: F-107 through F-115.
**Test gate**: a generated 10-slide deck exercising every feature opens clean in
all four viewers.

---

## Milestone 12, Charts (about 7 weeks)

**Goal**: create and render charts.

**End-of-milestone gate**: a chart created by rpptx opens in PowerPoint, its
data is editable, and it renders.

### F-117, oxml-sml workbook writer (L)
One worksheet, numeric and string cells, shared strings, defined ranges.
**Test gate**: the produced `.xlsx` opens in Excel and LibreOffice Calc.

### F-118, ChartML core types (L)
`CT_ChartSpace`, `CT_Chart`, `CT_PlotArea`, `CT_Title`, `CT_Legend`.
**Depends on**: F-063.
**Test gate**: a corpus chart part round-trips.

### F-119, Series and data references (L)
`c:ser`, `c:cat`, `c:val`, string and numeric references, and the caches.
**Depends on**: F-118.
**Test gate**: a chart written with a cache and a formula reference has both
consistent with one source of data.

### F-120, Axes (L)
`c:catAx`, `c:valAx`, `c:dateAx`, `c:serAx`, scaling, gridlines, tick marks,
label position, and paired `crossAx` ids.
**Depends on**: F-118.
**Test gate**: axis id pairing is consistent, and a corpus chart's axes round-trip.

### F-121, Bar and line plots (M)
**Depends on**: F-119, F-120.
**Test gate**: each round-trips and renders.

### F-122, Pie, doughnut, area, scatter and radar plots (L)
**Depends on**: F-121.
**Test gate**: each round-trips and renders.

### F-123, Data labels and number formats (M)
**Depends on**: F-119.
**Test gate**: a percentage-formatted label renders with the correct text.

### F-124, add_chart (L)
Writes the chart part, the workbook, both relationship sets, both content-type
overrides, and the graphic frame.
**Depends on**: F-117, F-121.
**Test gate**: a created chart opens in PowerPoint and "Edit Data" shows the
source values.

### F-125, Chart rendering: geometry (L)
Bars, lines, wedges, areas and markers as paths.
**Depends on**: F-121, F-093.
**Test gate**: a bar chart rasterises with bars at computed positions.

### F-126, Chart rendering: axes, gridlines and labels (L)
Nice-number tick selection, axis lines, tick labels, legend.
**Depends on**: F-125, F-098.
**Test gate**: a chart with a 0 to 100 value axis produces the expected tick set.

### F-127, Chart colour resolution (M)
Series colours from `c:spPr` or the theme accent cycle.
**Depends on**: F-125, F-055.
**Test gate**: an unstyled four-series chart uses accent1 through accent4.

### F-128, Preserved chart fallback (S)
Cached image if present, else a labelled placeholder with a diagnostic.
**Depends on**: F-125.
**Test gate**: a 3-D chart renders its cached image and records a diagnostic.

---

## Milestone 13, Bindings and tooling (about 4 weeks)

**Goal**: both libraries ship as crates, CLIs, WASM modules and Python wheels.

**End-of-milestone gate**: wheels install and pass the parity suites on every
target platform.

### F-129, oxml-py-support (M)
Word `ContentPath` and `PathSeg` values, the revision counter, the Rust
`StaleElementError`, and canonical `Length` conversion helpers. Presentation
path variants wait for F-136.
**Test gate**: a stale path raises the named error with both revisions in the
message.

### F-130, rdocx-py core (L)
`PyDocument`, lazy collections, paragraph and run handles.
**Depends on**: F-129, F-008.
**Test gate**: `doc.paragraphs[3]` held across `remove_content(1)` raises
`StaleElementError` rather than reading the wrong paragraph.

### F-131, rdocx-py formatting and tables (L)
Path-only font and paragraph-format sub-handles expose the bounded S33
formatting inventory with tri-state clearing. Lazy table, row, cell and nested
paragraph handles cover table style, alignment and width, plus cell text,
width and vertical alignment. Public facade accessors re-resolve every path.
**Depends on**: F-130, F-132.
**Test gate**: `r.font.bold` returns `None` when unset, not `False`.

### F-132, Python enums, units and exceptions (M)
The bounded `IntEnum` shims for paragraph alignment, table alignment, cell
vertical alignment and underline, pure-Python `Length` and `RGBColor` values,
the package exception hierarchy, and concrete mapping from Rust binding errors.
The types are top-level exports and retain the `rdocx.shared`,
`rdocx.enum.text` and `rdocx.enum.table` compatibility paths.
**Depends on**: F-129, F-130.
**Test gate**: `WD_ALIGN_PARAGRAPH.CENTER == 1` and `Inches(1) == 914400`.

### F-133, rdocx-py rendering with allow_threads (S)
**Depends on**: F-130.
**Test gate**: four concurrent `to_pdf` calls from a thread pool complete faster
than serial execution.

### F-134, Type stubs and py.typed (M)
Both mixed packages ship hand-written native-extension stubs and `py.typed`
markers. Strict installed-wheel smoke programs cover concrete handles,
collections, overloads, iterators, path-like inputs, byte outputs, and optional
values without duplicating inline-typed pure-Python modules. Bounded enums and
Length returns retain their semantic types, and factory-only native handles
remain non-constructible at type-check time.
**Depends on**: F-131, F-136.
**Test gate**: exact `mypy==2.3.0 --strict` and `stubtest` both pass against
freshly installed cp39-abi3 wheels.

### F-135, python-docx parity suite (M)
**Depends on**: F-131.
Pin and assert python-docx 1.2.0. Execute an explicit manifest of all executable
documentation examples inside the completed S33 surface from stable v1.2.0
tagged sources. Sixteen examples change only the import namespace. The exact
Quickstart held-row example uses the minimal public row re-fetch required by
strict global revision before its second cell assignment. Author the approved
structure with both writers, read both outputs with both libraries, and compare
normalized public records rather than package bytes. Preserve relative float
line spacing separately from absolute lengths and compare explicit table style
after save and reopen.
**Test gate**: `documented_s33_examples_run_with_declared_transformations`
passes for the exact seventeen-entry manifest, and the two-way normalized
differential agrees.

### F-136, rpptx-py (L)
An unpublished abi3-py39 mixed-layout binding over `Presentation`, using lazy
path-only slide, shape, text and table handles. The bounded surface includes
pure-Python presentation units and required shape enum values.
**Depends on**: F-129, F-116.
**Test gate**: the seven python-pptx 1.0.2 Getting Started workflows run with
the package namespace changed and minimal public re-fetches after structural
writes. Both readers agree on each writer, and normalized structures from the
two writers agree directly with that exact oracle version.

### F-137, wheels.yml (M)
Build `rdocx` and `rpptx` with maturin as abi3-py39 wheels for
manylinux_2_28 x86_64 and aarch64, musllinux_1_2 x86_64, macOS x86_64 and
arm64, and Windows x86_64. Build one source distribution per package. Every
compatible wheel is installed and tested in a fresh environment. A separate
job selects the exact six wheels and one source distribution for either
`py-rdocx-v*` or `py-rpptx-v*` and receives PyPI OIDC authority only for those
tag namespaces. Manual dispatch builds both projects and never publishes.
**Depends on**: F-134, F-136.
**Test gate**: the local exact-product contract and its negative mutations
pass, both native wheels and source distributions build, and both native wheels
install and pass their compatible package, typing, and stub gates. The first
reviewed hosted dispatch supplies cross-platform execution evidence.

### F-138, PR-time Python job (S)
`maturin develop && pytest`.
**Depends on**: F-137.
**Test gate**: the job fails when a binding test fails.

### F-139, Rewrite rdocx-wasm (L)
Wrap `rdocx::Document` and keep the existing JavaScript method names. The
default-on `system-fonts` feature is forwarded through `rdocx-layout` and
`rdocx`, while `rdocx-wasm` disables it and retains unconditional bundled font
data. An inline Node regression exercises the same package-preserving contract
as the native gate.
**Depends on**: F-029.
**Test gate**: a document with images, headers and numbering round-trips through
`fromBytes` and `toDocxBytes` with every part intact. This is the R-class
regression gate.

### F-140, wasm CI job (S)
**Depends on**: F-139, F-142.
**Test gate**: locked `cargo check --target wasm32-unknown-unknown` and
`wasm-pack test --node` run for both WASM packages on PRs.

### F-141, to_pdf in the browser (M)
**Depends on**: F-139, F-001.
**Test gate**: a wasm-pack node test produces a non-empty PDF with embedded fonts.

### F-142, rpptx-wasm (M)
Wrapping the real facade, in two feature profiles.
**Depends on**: F-116.
**Test gate**: the default profile is under 1 MB gzipped and round-trips a deck.

### F-143, oxml-cli-support (S)
Range parsing, output-path defaulting, the versioned JSON envelope.
**Test gate**: `2,4-6` parses to the expected set, and the envelope carries
`"schema": 1`.

### F-144, rpptx-cli (L)
`inspect`, `text`, `convert`, `diff`, `replace`, `validate`, `render`.
**Depends on**: F-143, F-116, F-104.
**Test gate**: `validate` exits non-zero on a corrupted deck and zero across the
corpus.

### F-145, rpptx-cli thumbnail and outline (M)
**Depends on**: F-144.
**Test gate**: `thumbnail` produces a proportional 320-pixel-wide PNG of slide
one, and `outline` prints each title once followed by the recursive paragraph
tree with stable level indentation.

### F-146, npm publication (S)
`@tensorbee/rdocx-wasm` and `@tensorbee/rpptx-wasm` build as release bundler
packages under exact checksum-pinned wasm-opt 125. Pull-request CI packs and
installs both tarballs locally without registry credentials or publication
authority.
**Depends on**: F-140, F-142.
**Test gate**: `npm pack` produces an installable tarball for each, and both
installed packages retain their exact metadata, WASM, JavaScript glue,
TypeScript declaration, and import.

---

## Milestone 14, Word collaboration layer (about 4 weeks)

**Goal**: the parts of a document that exist because more than one person
touched it. All four are preserved verbatim today and none is addressable.

Commercial libraries treat this as the dividing line. Aspose.Words, Spire.Doc
and GemBox all sell revision and comment APIs, and `python-docx` has offered
neither in a decade of requests. Nothing in the Rust ecosystem has any of it.

**End-of-milestone gate**: a document carrying tracked changes, comments,
content controls and bookmarks round-trips byte-identically in the parts this
milestone does not model, and every one of the four is readable and writable
through the public API.

### F-147, Comment model and part (M)
`word/comments.xml`, `CT_Comment` and `CT_Comments`, plus the
`w:commentRangeStart`, `w:commentRangeEnd` and `w:commentReference` anchors in
the body. Today the part survives because `OpcPackage` writes every part it
holds, which means a comment is never lost and never reachable.
**Depends on**: none.
**Test gate**: round-trip. A document with three comments, one spanning two
paragraphs, reloads with every anchor in the same place and saves byte-identical.

### F-148, Comment API (M)
`Document::comments`, `add_comment` over a run range, `reply_to`, `resolve` and
`remove`. Replies use `w:commentsExtended` and the paragraph-id linkage, which
is what Word itself reads.
**Depends on**: F-147.
**Test gate**: regression. A comment added over a range, replied to and resolved
opens in Word with the thread intact.

### F-149, Revision model (L)
`w:ins`, `w:del`, `w:delText`, `w:moveFrom`, `w:moveTo`, and the property-change
elements `w:rPrChange`, `w:pPrChange`, `w:tblPrChange` and `w:sectPrChange`.
These are captured as raw XML today, listed in the modelled-children exclusions
in `numbering.rs` and `text.rs`.
**Depends on**: none.
**Test gate**: round-trip. Every revision element survives a load and save
unchanged, and each is reported with its author, timestamp and kind.

### F-150, Accept and reject revisions (L)
`accept_all`, `reject_all`, and the same two scoped to an author, a date range
or a single revision id. Rejecting an insertion removes content, rejecting a
deletion restores it, and a property change reverts to the recorded prior value.
**Depends on**: F-149.
**Test gate**: regression. Accepting every revision produces the document Word
produces from the same input, compared as normalised body XML.

### F-151, Revision display in the renderer (M)
Rendering shows insertions underlined, deletions struck through, and a change
bar in the margin, or renders the accepted view. The choice is a render option
and the default is the accepted view, because that is the document a reader
means when they ask for a PDF.
**Depends on**: F-149.
**Test gate**: golden. Both views of one document render, and the accepted view
is pixel-identical to the same document with revisions accepted and removed.

### F-152, Content control model (L)
`w:sdt`, its `w:sdtPr` properties and `w:sdtContent`, at block, row, cell,
paragraph and run level. `table.rs` already unwraps these to find rows and
cells, so the traversal exists and the model does not.
**Depends on**: none.
**Test gate**: round-trip. Controls at all five nesting levels survive, and each
is reported with its tag, alias, id and type.

### F-153, Content control binding (M)
Read and write a control's value by tag or alias, and bind a control set to a
key-value map in one call. Includes the `w:dataBinding` XPath into a custom XML
part, which is how document-assembly products drive Word.
**Depends on**: F-152.
**Test gate**: regression. A control set bound to a map produces the expected
text, and a bound custom XML part updates both the part and the display text.

### F-154, Bookmarks and cross-references (M)
`w:bookmarkStart` and `w:bookmarkEnd`, a bookmark collection, insertion over a
range, and `REF` and `PAGEREF` targets resolved against them.
**Depends on**: none.
**Test gate**: regression. A bookmark inserted over a range is listed, its text
is readable, and a cross-reference to it resolves to the right page after
pagination.

### F-155, Document protection (M)
`w:documentProtection` in settings: read-only, comments-only, tracked-changes-
forced and forms-only, with the hash and salt Word writes. Reading the setting
matters more than enforcing it, because a consumer needs to know the author's
intent.
**Depends on**: none.
**Test gate**: regression. Each protection mode round-trips with its hash
intact, and the mode is reported through the public API.

---

## Milestone 15, Charts beyond PowerPoint (about 2 weeks)

**Goal**: one chart engine, two document families. `oxml-chart` owns the
format-neutral model and renderer. `rpptx-chart` remains an exact deprecated
re-export for existing consumers.

`python-docx` has no chart API at all. The standard workaround is rendering a
chart to PNG and pasting it, which loses every bit of editability. Apache POI
and docx4j both have native Word charts, and so does every commercial library.

**End-of-milestone gate**: a Word document gains a native chart that opens
editable in Word, and renders identically to the same chart in a deck.

### F-156, Extract oxml-chart (L)
Move `rpptx-chart` to `oxml-chart` with no behaviour change. A pure rename and
re-export, with the deprecation shim pattern F-015 and F-022 already
established.
**Depends on**: none.
**Test gate**: regression. The hash harness is byte-identical across the move,
and every existing chart test passes against the new path. This is a file move,
so folding any behaviour change into it is forbidden.

### F-157, Word chart part and embedded workbook (M)
The chart part, its relationship from `document.xml`, and the embedded
`.xlsx` workbook Word requires. `oxml-sml` already writes exactly the one
worksheet a chart needs, which is the whole reason it exists.
**Depends on**: F-156.
**Test gate**: round-trip. A document with a chart part saves with the part, its
relationship, its content type and its embedded workbook, and Word opens it
without repair.

### F-158, Document::add_chart (M)
The Word-side authoring API, matching the shape of `rpptx`'s `add_chart` so a
reader who knows one knows the other.
**Depends on**: F-157.
**Test gate**: regression. A bar, line and pie chart added to a document carry
the series, categories and number formats they were given.

### F-159, Chart rendering in the Word paginator (M)
An anchored or inline chart lays out and renders through the same path as an
image, delegating to the chart renderer for its content.
**Depends on**: F-158.
**Test gate**: golden. A chart in a Word document renders pixel-identical to the
same chart on a slide at the same size.

---

## Milestone 16, Document automation (about 5 weeks)

**Goal**: generate documents from data rather than editing them by hand. This
is the largest commercial category. Aspose sells a LINQ reporting engine,
docxtpl is one of the most-used Python packages in the space, and every
document-assembly product is built on fields, content controls and merges.

`rdocx` already has `replace_text`, `replace_regex`, `replace_all` and
`replace_many_in_chart_xml`, which covers substitution and nothing structural.

**End-of-milestone gate**: a template with loops, conditionals and a repeating
table row produces a correct document from a JSON data model, and every field in
it evaluates to the value Word computes.

### F-160, Field instruction parser (L)
`w:fldSimple` and the `w:fldChar` plus `w:instrText` run sequence, parsed into a
field name, arguments and switches. `text.rs` already extracts `w:instr` for the
simple form.
**Depends on**: none.
**Test gate**: unit. Every field form in the corpus parses, including nested
fields and instructions split across runs, which is how Word actually writes
them.

### F-161, Field evaluation engine (L)
`IF`, `REF`, `PAGEREF`, `SEQ`, `DOCPROPERTY`, `DOCVARIABLE`, `STYLEREF`,
`INCLUDETEXT`, `DATE`, `TIME`, `FILENAME`, `AUTHOR` and `MERGEFIELD`, plus the
formatting switches. `PAGE` and `NUMPAGES` already evaluate during pagination.
**Depends on**: F-160, F-154.
**Test gate**: regression. Each supported field evaluates to the value Word
computes for the same document, checked against a pinned expected set.

### F-162, Field update policy (M)
Update on demand, update on save, and leave alone, with the dirty flag Word
sets. A field whose result is cached must not be silently recomputed, because a
document may legitimately carry a stale result on purpose.
**Depends on**: F-161.
**Test gate**: regression. Each policy produces the expected result cache, and
an unsupported field keeps its cached result rather than blanking.

### F-163, Template syntax (L)
A tag syntax over the existing placeholder machinery, resolving inside runs that
Word has split mid-tag, which is the failure every naive implementation hits.
**Depends on**: none.
**Test gate**: unit. A tag split across five runs with different formatting
resolves, and the surrounding formatting is preserved.

### F-164, Loops and conditionals (L)
Block-level repetition and inclusion over a data model, at paragraph, row and
section granularity.
**Depends on**: F-163.
**Test gate**: regression. A template with a nested loop and a conditional
produces the expected document from a fixture data model.

### F-165, Repeating table rows and lists (M)
The two structures that need their own handling: a row that repeats keeps its
formatting and its merged cells, and a repeated list item keeps its numbering
continuous.
**Depends on**: F-164.
**Test gate**: regression. A three-row template over ten records produces thirty
rows with the banding and numbering intact.

### F-166, Mail merge (M)
A record set driving `MERGEFIELD`, with one document per record or one document
with a section per record.
**Depends on**: F-161, F-164.
**Test gate**: regression. A merge over a fixture record set produces the
expected documents, and an absent field renders empty rather than failing.

### F-167, Document comparison (L)
Compare two documents and express the difference as tracked revisions, scoped to
body text, tables and list structure. Formatting-only differences are recorded
as a diagnostic rather than a revision, which keeps this one story instead of
three.
**Depends on**: F-149.
**Test gate**: regression. Comparing a document with its edited copy produces
revisions that, when accepted, reproduce the edited copy exactly.

### F-168, Watermarks (S)
Text and image watermarks through the header `w:pict` shape Word uses, readable
and writable, and rendered.
**Depends on**: none.
**Test gate**: golden. A watermark renders behind body text on every page.

---

## Milestone 17, Security and compliance (about 3 weeks)

**Goal**: files an enterprise or a public body can accept. Encryption and
signatures are table stakes in commercial libraries and absent from every open
source Office library in Python and Rust. Apache POI is the only open
implementation of OOXML agile encryption worth reading.

Tagged PDF is a legal requirement for public-sector documents in the EU and the
United States, and a LibreOffice-based pipeline cannot produce it well. The PDF
backend here is ours, so it can.

**End-of-milestone gate**: an encrypted document opens with its password, a
signed document verifies, and a rendered PDF passes a PDF/UA structure check.

### F-169, Agile encryption, read (L)
ECMA-376 Part 4 agile encryption: the `EncryptionInfo` stream, key derivation,
and AES decryption of the package. This is the difference between opening a
protected file and telling the user to go and find Word.
**Depends on**: none.
**Test gate**: regression. A password-protected document produced by Word opens
with the right password and fails cleanly with the wrong one.

### F-170, Agile encryption, write (M)
Save with a password, using the same parameters Word writes, so the result opens
in Word rather than only in this library.
**Depends on**: F-169.
**Test gate**: round-trip. A document encrypted here decrypts here, and the
parameters match a Word-encrypted reference byte for byte where the spec fixes
them.

### F-171, Digital signature verification (L)
Read `_xmlsignatures`, verify the signature over the declared part set, and
report which parts a signature actually covers, since a signature over a subset
is the usual attack.
**Depends on**: none.
**Test gate**: regression. A validly signed document verifies, and a document
modified after signing fails with the changed part named.

### F-172, Digital signature creation (M)
Sign a package with a supplied key and certificate.
**Depends on**: F-171.
**Test gate**: round-trip. A document signed here verifies here and in Word.

### F-173, Tagged PDF structure tree (L)
Emit `/StructTreeRoot`, marked content, heading levels, list structure, table
headers and alternate text from the document's own semantics, which the layout
engine already knows because `audit_accessibility` reads them.
**Depends on**: none.
**Test gate**: regression. A rendered PDF carries a structure tree whose heading
and list nesting matches the source document.

### F-174, PDF/A conformance (M)
PDF/A-2b and PDF/A-3b output: embedded fonts already, plus the output intent,
metadata and the prohibited-feature checks.
**Depends on**: F-173.
**Test gate**: regression. A rendered PDF passes a conformance check for the
declared level.

### F-175, Redaction (M)
Remove text and its traces rather than drawing a black box over it, covering the
body, comments, revisions, metadata and the embedded workbook of any chart.
**Depends on**: F-147, F-149.
**Test gate**: regression. Redacted text is absent from every part of the saved
package, checked by scanning the raw zip rather than the model.

---

## Milestone 18, Format breadth (about 5 weeks)

**Goal**: read and write the formats users actually have, rather than the one
format we prefer. Aspose.Words converts between roughly twenty. The gap that
costs real users is inbound: a library that cannot read RTF or HTML cannot be
put in front of a corpus nobody curated.

Rendering is already format-neutral below the facade, so every writer here is a
new front end onto a layout engine that exists.

**End-of-milestone gate**: each format round-trips at its declared fidelity
level, and every lossy conversion records a diagnostic naming what it dropped.

### F-176, RTF reader (L)
The native `rdocx` facade reads the Word-written RTF subset through
`Document::from_rtf_bytes` and `Document::open_rtf`. The reader owns bounded
control-word scanning, destination and group state, Unicode fallback handling,
font and colour tables, list tables and overrides, code-page decoding, table
rows, and PNG or JPEG picture projection. It converts text, run and paragraph
formatting, tables, lists, and images into the normal `Document` tree. Safe
lossy skips return stable diagnostics naming the dropped destination or
formatting control, while malformed RTF fails closed through `Error::Rtf`.
**Depends on**: none.
**Test gate**: differential. An RTF file converted to docx here matches the same
file opened and saved as docx by the pinned oracle, compared structurally.

### F-177, RTF writer (M)
The native `rdocx` facade writes the F-176 RTF fidelity boundary through
`Document::to_rtf_bytes` and `Document::save_rtf`. The writer allocates font,
colour, list, and image references deterministically, emits header tables
before body content, resets formatting at paragraph, run, cell, and row
boundaries, and writes non-ASCII text as signed UTF-16 RTF Unicode controls.
It preserves supported text, run and paragraph formatting, tables, multilevel
lists, and PNG or JPEG pictures with truncating goal dimensions. Unsupported
or lossy public properties and retained raw XML produce one stable
location-aware diagnostic while supported siblings continue. Output growth,
picture hex expansion, and diagnostics are bounded. Path saves serialize
first, stage a same-directory temporary file, sync it, and publish with the
shared portable replacement helper.
**Depends on**: F-176.
**Test gate**: round-trip. A document written to RTF and read back preserves
text, formatting, tables, lists and images.

### F-178, HTML import (L)
The native Word facade accepts bounded UTF-8 HTML5 documents and fragments from
strings or paths. Browser-grade tree repair projects source-ordered paragraphs,
runs, headings, block quotes, preformatted text, hard breaks, nested lists, and
spanned tables directly into the existing Word model. Inline declarations and
embedded type, class, id, descendant, and child selectors apply the supported
font, decoration, colour, alignment, spacing, and indentation subset by
specificity and source order. Stable path-aware diagnostics report parser
repairs, unsupported CSS, external resources, and dropped visible constructs.
Input, retained text, DOM, projection, table, and diagnostic ceilings fail
closed, and every candidate saves and reopens before publication. No resource
is fetched and no Python, WASM, or CLI API is added.
**Depends on**: none.
**Test gate**: regression. A fixture set of HTML documents produces the expected
paragraph, run, table and list structure, with unsupported CSS recorded as a
diagnostic.

### F-179, ODT reader (L)
The native Word facade reads bounded OpenDocument Text ZIP packages and
projects supported text, formatting, lists, tables, and images into a fresh
editable document. Archive names, encryption, compression, and expansion are
validated before namespace-aware XML parsing. Default, named, parent, and
automatic styles resolve into effective Word formatting. Stable source-path
diagnostics identify safe lossy skips, and fatal failures expose no partial
document. The ODT boundary is a private two-way facade conversion rather than
an OPC package or a retained second document model. Python, WASM, and CLI
surfaces do not gain ODT entry points.
**Depends on**: none.
**Test gate**: differential. A source-built ODT converted here matches the exact
pinned LibreOffice conversion by normalized body structure, formatting, lists,
tables, and image content without comparing package serialization details.

### F-180, ODT writer (L)
The native Word facade writes the F-179 fidelity boundary through
`Document::to_odt_bytes` and `Document::save_odt`. The private writer walks the
owned document tree without mutating it, materializes effective paragraph and
run formatting, emits nested lists and valid table spans, and copies supported
inline image bytes at their truncating EMU dimensions. Automatic styles,
media paths, manifest entries, ZIP metadata, and package order are
deterministic and bounded. Unsupported Word content returns stable path-aware
diagnostics while supported siblings continue. Path saves serialize first,
stage and sync a sibling file, and publish through the portable replacement
primitive. Python, WASM, and CLI surfaces do not gain ODT export methods.
**Depends on**: F-179.
**Test gate**: round-trip. Text, formatting, tables, lists and images survive.

### F-181, EPUB export (M)
The native Word facade exports bounded deterministic EPUB 3 bytes and atomic
path saves with stable lossy-conversion diagnostics. Outline roots split the
source-ordered spine. Pre-heading content becomes front matter, nested headings
remain nested navigation entries, and a document without headings produces one
item. The private writer packages semantic XHTML, shared CSS, metadata, and
relationship-resolved core PNG, JPEG, and GIF images through the existing `zip`
dependency. Media eligibility requires byte sniffing and structural validation,
never a filename fallback. SVG and malformed media are diagnosed and omitted.
Standard ordered marker formats remain semantic list styles. Stable diagnostics
cover unsupported marker details, table-cell list flattening, paragraph style
effects, deep headings, revision flattening, and dropped document metadata.
Numbered headings remain semantic headings inside their list items. Supported
image descriptions become alternative text, while other simplified drawing and
text-spacing properties are diagnosed. Page breaks are emitted as conforming
flow content, column breaks are diagnosed as simplified, and supported absolute
links pass an RFC 3986 syntax check before emission.
Heading labels exclude dropped content-control trees. Final section properties,
style-derived deep headings, non-basic underline styles, patterned or invalid
shading, table-cell shading, document backgrounds, visible default paragraph
style and document-default effects, and both preserved deleted-text losses have
stable diagnostics. Revision, change, and raw-only defaults are inert. Indexed
PNG palettes must fit the IHDR bit-depth capacity, and HTTP user information
accepts only RFC 3986 user-information characters.
Python, WASM, and CLI surfaces remain unchanged.
**Depends on**: none.
**Test gate**: regression. A source-built generated EPUB passes exact
EPUBCheck 5.3.0 and its spine matches the document outline.

### F-182, SVG page export (M)
A rendered page as SVG, from the same `PageFrame` the PDF and PNG backends
consume. Text stays text, so the output is searchable and scalable.
**Depends on**: none.
**Test gate**: golden. An SVG page rasterises to the same pixels as the PNG
backend at the same dpi, within the recorded tolerance.

### F-183, Image export options (S)
Multi-page TIFF, JPEG quality, transparent PNG backgrounds, and a page range on
every image entry point.
**Depends on**: none.
**Test gate**: regression. Each option produces the declared output and a page
range selects exactly the requested pages.

---

## Milestone 19, Advanced spreadsheets (about 17 weeks)

**Goal**: `rxlsx`, a loss-aware, headless spreadsheet lifecycle engine rather
than another cell reader or report writer.

**This milestone may supersede a recorded permanent non-goal only after its
go or no-go gate.**
`docs/hld/02-scope-and-non-goals.md` states that `oxml-sml` is not a spreadsheet
library and must not grow into one without a separate decision. F-184 is that
decision, and nothing else in this milestone may start before an affirmative
decision lands.

OPC, DrawingML, the chart engine, the layout engine and the PDF backend all
exist and are format-neutral, which lowers the cost of a third family. That is
not sufficient reason to build one. F-184 must reassess the Rust ecosystem when
S103 begins. M19 proceeds only if no credible maintained crate provides the
combined lifecycle required here: open an existing advanced workbook, preserve
what is not executed, edit typed features, recalculate formulas and local
pivots, refresh a declared Power Query subset, automate it through an Office
Scripts-compatible surface, save it, and render it without Excel.

Support is always classified as preserve, model and edit, or execute and
refresh. Unsupported execution never destroys the stored workbook state or
silently substitutes a result. Power Pivot and OLAP models, proprietary cloud
connectors, VBA, XLM, custom functions, Python cells, and Microsoft-hosted
Office Scripts storage remain preservation and diagnostic boundaries in this
milestone.

**End-of-milestone gate**: a representative advanced workbook round-trips
without losing unsupported parts, formulas and worksheet-backed pivots
recalculate to the pinned Excel values, selected Power Query M transformations
refresh through allowed connectors, an Office Scripts-compatible automation
fixture edits the workbook in a sandbox, and the resulting sheets and charts
render to PDF.

### F-184, Advanced spreadsheet go or no-go (S)
The go or no-go decision record. Reassess the maintained Rust spreadsheet
ecosystem at S103, state whether the combined lifecycle gap still exists, and
archive M19 if it does not. If it does, amend `02-scope-and-non-goals.md`, define
the boundary between `oxml-sml` as chart support and `rxlsx` as a library, and
publish the preserve, model, and execute classification for every advanced
feature in this milestone. Compare the planned boundary with `calamine`,
`rust_xlsxwriter`, `umya-spreadsheet`, `xls`, and any credible successor without
claiming that simple read or write support is a differentiator.
Assess the concrete demand in [Issue 281](https://github.com/tensorbee/rdocx/issues/281)
from `hadim`: template filling, small preservation-safe edits and a consistent
CLI/Python workflow with rendering. Compare integration, installation,
maintenance and release costs, including reuse behind a consistent facade.
Evaluate the utility and limits of a reader/editor stage before calculation
and pivots, retaining formula and pivot state with explicit stale-result
diagnostics when edits cannot be recalculated. The existing S112 distribution
boundary remains until a separate reviewed roadmap decision changes it.

The reporter's [follow-up](https://github.com/tensorbee/rdocx/issues/281#issuecomment-6063901190)
defines a Google Sheets review workflow: read and change cell text, edit a
shared-formula column and preserve reviewer comments. Ordinary spreadsheet
reading is already covered in that workflow. The differentiators are one
CLI/Python shape and installation, Rust performance and safety, loss-aware
editing and later rendering without Excel. The requested first cut preserves
all unmodeled parts, including threaded comments and `commentsmeta*`, data
validation, conditional formatting and defined names. It reads values and
types, shared strings, formats and styles, merged ranges, formulas and cached
results. Edits include values, formulas and styles, rows and columns, sheets,
widths and heights, frozen panes and auto-filters, with atomic output. Shared
formula structure must survive. The decision must choose explicit stale-cache
invalidation and recalculate-on-load, or a separately bounded evaluator for
arithmetic, references, SUM, AVERAGE, MIN, MAX and IF. Chart authoring is not a
requested first-cut need. Rendering is a desired second step. These are inputs
to F-184, not S90 implementation or an approved earlier release boundary.

The [maintainer commitment](https://github.com/tensorbee/rdocx/issues/281#issuecomment-6064533994)
confirms preservation tests and the review workflow first, then reading and
styled edits with explicit stale-cache handling. A bounded evaluator and
rendering follow, with chart authoring deferred. Pivot refresh, Power Query
and scripting remain longer-term goals. F-184 must reconcile the scheduled
stories and any proposed reader/editor distribution boundary with that order
before approving implementation. S90 records this direction without claiming
that the conditional spreadsheet programme or an earlier release is approved.
**Depends on**: none.
**Test gate**: regression. The scope document and capability matrix state one
non-contradictory boundary, and every scheduled spreadsheet story maps to a
declared preserve, model, or execute outcome.

### F-204, Spreadsheet corpus and compatibility matrix (M)
A pinned, licensed corpus of ordinary and advanced xlsx workbooks covering
formulas, tables, charts, conditional formats, validation, pivots, slicers,
Power Query metadata, external connections, script associations, and preserved
unsupported extensions. Record Excel and LibreOffice identity and expected
cached results separately.
**Depends on**: F-184.
**Test gate**: regression. The fetcher verifies every checksum and licence,
refuses an unpinned workbook, and reports the declared capability class for
every advanced part in the corpus.

### F-185, Workbook and worksheet model (L)
Workbook, sheets, rows, columns, cells, cell types, merged ranges and defined
names. The ownership model keeps unsupported package parts attached to their
relationships so an edit does not turn into a lossy rewrite.
**Depends on**: F-184.
**Test gate**: round-trip. Every element survives a load and save unchanged.

### F-186, Shared strings, styles and number formats (L)
The three tables that make xlsx compact and make naive implementations wrong:
the shared string table, `styles.xml` with its indexed formats, and the built-in
plus custom number format codes.
**Depends on**: F-185.
**Test gate**: round-trip. A workbook with every built-in format and twenty
custom ones preserves each cell's displayed value.

### F-189, Formula parser (L)
The A1 and R1C1 grammars, operators, ranges, cross-sheet and cross-workbook
references, and the shared-formula compression Excel writes.
**Depends on**: F-185.
**Test gate**: unit. Every formula in the corpus parses and re-serialises
identically.

### F-205, Excel tables and structured references (L)
Typed worksheet tables, totals rows, calculated columns, table styles,
autofilters, sorting, and structured formula references. Table growth and
column mutation update dependent ranges without rewriting unrelated worksheet
content.
**Depends on**: F-186, F-189.
**Test gate**: differential. Table edits, filters, totals, and structured
references save to the same effective values and ranges as the pinned Excel
oracle.

### F-206, Advanced worksheet objects (L)
Comments, hyperlinks, rich text cells, images, drawings, row and column groups,
hidden state, freeze panes, page breaks, sparklines, and modern image cells.
External content follows an explicit offline-by-default policy with allowed
schemes, limits, and diagnostics.
**Depends on**: F-186.
**Test gate**: round-trip. Every supported object remains typed and editable,
unsupported siblings remain byte-preserved, and external content is never
fetched without an explicit policy.

### F-187, Reader (L)
Streaming read of the sheet XML, because a spreadsheet is the one Office format
that is routinely too large to hold in memory as a tree.
**Depends on**: F-186, F-206.
**Test gate**: regression. A 100 MB fixture reads within a bounded memory
ceiling, asserted rather than assumed.

### F-188, Writer (L)
Streaming write, with the same ceiling.
**Depends on**: F-187, F-205.
**Test gate**: round-trip. A generated workbook opens in Excel without repair.

### F-190, Calculation engine (L)
Dependency graph, evaluation order, cycle detection, and the function set that
covers the overwhelming majority of real sheets: maths, statistics, text,
logical, date, lookup, dynamic arrays, spill ranges, and structured references.
**Depends on**: F-189.
**Test gate**: differential. Recalculated values match the values Excel stored
in a pinned corpus, cell for cell, with unsupported functions listed rather than
silently wrong.

### F-191, Charts in spreadsheets (M)
The chart part on a worksheet, reusing `oxml-chart` for the third time.
**Depends on**: F-156, F-185.
**Test gate**: round-trip. A chart on a sheet saves, reopens and renders.

### F-192, Conditional formatting and data validation (M)
Both are widely used and both are commonly dropped by libraries that claim
round-trip fidelity.
**Depends on**: F-186.
**Test gate**: round-trip. Every rule type survives with its ranges and
priorities.

### F-193, Pivot cache and table model (L)
Typed pivot definitions, cache definitions, cache records, row, column, data,
and filter fields, grouping, calculated fields, layouts, and worksheet or table
sources. External and OLAP sources remain attached and preserved when they
cannot be executed locally.
**Depends on**: F-188, F-190.
**Test gate**: round-trip. A workbook with worksheet, external, and OLAP pivots
preserves every source and cache, exposes the supported local model, and never
claims that an unavailable source refreshed.

### F-207, Pivot recalculation engine (L)
Refresh worksheet and table-backed pivot caches, aggregate supported fields,
apply filters and grouping, and regenerate the transient output cells after
source edits. Unsupported aggregation or source kinds retain their last cached
result with a diagnostic.
**Depends on**: F-193.
**Test gate**: differential. Mutating each source fixture and refreshing its
pivot produces the same fields, aggregates, filters, cache records, and visible
cells as the pinned Excel oracle.

### F-208, Slicers, pivot charts, and Data Model boundary (L)
Model and edit slicer caches, slicers, timelines, and pivot-chart relationships
over supported local pivots. Preserve and inspect Power Pivot and Data Model
parts, relationships, and measures without promising VertiPaq or DAX execution.
**Depends on**: F-191, F-207.
**Test gate**: differential. Slicer selections and pivot charts follow a local
pivot refresh, while Data Model parts remain relationship-complete and
byte-preserved after unrelated edits.

### F-209, Power Query package and M language (L)
Preserve and model workbook queries, connections, load destinations, refresh
metadata, and M source. Parse and evaluate the bounded M language core needed
for tables, records, lists, functions, `let` expressions, joins, grouping,
filtering, projection, and type conversion.
**Depends on**: F-188, F-190.
**Test gate**: differential. Corpus M programs parse and reserialize without
semantic drift, and pure transformations produce the pinned Power Query tables
or an explicit unsupported-function diagnostic.

### F-210, Power Query execution and connectors (L)
Execute an allowlisted first connector set for workbook tables, CSV, JSON, and
HTTP. Enforce credential isolation, privacy levels, source-combination rules,
timeouts, byte and row limits, deterministic caching, and offline operation.
Query folding is limited to connectors whose contract is explicitly tested.
**Depends on**: F-209.
**Test gate**: differential. Source-built refresh scenarios match the pinned
Power Query outputs, unsafe source combinations fail closed, and the same
fixture is deterministic when the network is disabled and cached input is
provided.

### F-211, Office Scripts artifacts and ExcelScript surface (L)
Model external `.osts` source and workbook associations without pretending the
script lives inside xlsx. Provide an explicitly versioned compatibility surface
for workbook, worksheet, range, table, chart, pivot, and query operations.
Microsoft OneDrive, SharePoint, Power Automate, and tenant identity remain
external services rather than hidden runtime dependencies.
**Depends on**: F-191, F-192, F-207, F-209.
**Test gate**: regression. Typed automation examples compile against the
declared compatibility surface, associations survive round-trip, and missing
external scripts produce diagnostics without modifying the workbook.

### F-212, Sandboxed Office Scripts runtime (L)
Execute the supported TypeScript and JavaScript subset against the same Rust
workbook model with CPU, memory, call-count, and output limits. Network access
is denied by default and uses the same explicit policy boundary as Power Query
when enabled.
**Depends on**: F-210, F-211.
**Test gate**: differential. Representative Office Scripts that edit ranges,
tables, charts, pivots, and query results match Excel's resulting workbook
state, while infinite loops, excessive allocation, unavailable APIs, and
unapproved external calls fail without partial mutation.

### F-194, Sheet rendering (L)
Page setup, print areas, repeating rows and columns, scaling, and the grid
itself, through the existing layout and PDF backends. Rendered output includes
supported conditional formats, drawings, charts, refreshed pivots, and print
objects.
**Depends on**: F-191, F-192, F-206, F-208.
**Test gate**: golden. A rendered sheet matches the pinned oracle render within
the recorded SSIM threshold.

### F-195, rxlsx distribution (L)
The facade, `rxlsx-cli`, `rxlsx-wasm` and the Python wheel, following the shape
M13 established for the other two families.
**Depends on**: F-188, F-194, F-212.
**Test gate**: regression. The parity suite passes on every target platform,
and each target reports the same unsupported feature and execution-policy
diagnostics.

---

## Milestone 20, Fidelity at scale (about 3 weeks)

**Goal**: prove the Word renderer against documents nobody here wrote.

PowerPoint fidelity is measured against 50 fetched decks with an SSIM harness.
Word fidelity rests on seven samples this project generates itself, so it can
catch a regression against its own output and can never catch a disagreement
with how Word actually renders. That asymmetry is the largest untested surface
in the workspace.

**End-of-milestone gate**: the Word corpus renders at the declared SSIM
threshold, and text shaping is correct for the scripts the corpus contains.

### F-196, Word corpus (M)
A pinned, fetched document corpus with the same provenance and licence
discipline as the deck corpus, covering business letters, reports, forms, legal
documents with revisions, and multi-script text.
**Depends on**: none.
**Test gate**: regression. The fetcher verifies every checksum and refuses a
corpus that does not match.

### F-197, Word SSIM harness (L)
The analogue of `pptx_ssim_harness.py`, comparing rendered pages against the
pinned oracle with the same trend-reference and hard-gate split.
**Depends on**: F-196.
**Test gate**: regression. The harness reports per-page SSIM, and a deliberate
layout change moves it.

### F-198, Hyphenation (L)
Liang hyphenation with language-specific patterns, which changes line breaking
and therefore every subsequent line. Word hyphenates and this renderer does not,
so any hyphenated document currently differs from the first hyphenated line
onward.
**Depends on**: F-197, F-X059, F-X066.
**Test gate**: golden. A hyphenated document matches the oracle's line breaks
within the recorded tolerance, and the harness delta is declared.

### F-199, Complex script shaping (L)
Arabic joining and shaping, Indic reordering and clusters, Thai breaking, and
CJK line-breaking rules. The shaper handles these and the line breaker does not
know their rules.
**Depends on**: F-196, F-X059.
**Test gate**: golden. Multi-script corpus pages match the oracle within the
recorded threshold.

### F-200, Vertical and bidirectional text (M)
Right-to-left paragraph direction, mixed-direction runs, and the vertical text
directions the deck renderer currently approximates.
**Depends on**: F-199, F-X059.
**Test gate**: golden. A bidirectional document renders with the correct visual
order.

### F-201, Large document performance (L)
A bounded memory ceiling and a stated throughput floor for a thousand-page
document, with the paginator and the renderer both measured.
**Depends on**: none.
**Test gate**: regression. A thousand-page fixture paginates and renders within
the asserted ceiling and floor.

### F-202, Incremental layout (L)
Re-lay out only what a mutation invalidated, rather than the whole document. The
layout cache added in F-009 is all or nothing, which is what makes an editing
session quadratic.
**Depends on**: F-201.
**Test gate**: regression. Editing one paragraph of a thousand-page document
re-lays out a bounded number of pages, asserted by counting layout invocations.

### F-203, Reader compatibility corrections (M)
Namespace-aware table-cell property recognition and schema-slot preservation for
numbering-level raw XML. Foreign same-local-name elements remain opaque,
byte-identical XML, and raw content before `w:suff` remains before that typed
element after a round trip.
**Depends on**: none.
**Test gate**: regression. Foreign `tcW` XML remains unmodelled and
byte-identical, and an `isLgl` raw child stays before `suff` after parse and
write.

### External Word benchmark, S102

Issue 377 reports that `neurotic_docx_bench` scores `rdocx convert` against
pinned Microsoft Word PDF exports. Its 2026-10-14 cohort ranks rdocx 0.16.0
eighth of ten at an ITT median of 45.90. These stories reproduce that score
locally, then close the largest measured gaps. The benchmark corpus is never
committed, because ODC-By covers the collection and not the individual files.

### F-313, External Word benchmark reproduction loop (S)
A pinned local run of the benchmark's own scorer over its 400-document
conversion set and Word PDFs, producing a per-document score, page-count and
failure table for one rdocx build. No Word installation is required.
**Depends on**: none.
**Test gate**: regression. The released 0.16.0 binary reproduces the published
ITT median within the scorer's recorded noise, and the per-document table is
written outside the repository.

### F-314, Benchmark conversion failures and startup latency (M)
Fix the three documents that fail to convert in the published cohort, and
measure where process startup time goes, including system font discovery,
before reducing it.
**Depends on**: F-313.
**Test gate**: regression. All three documents convert, and the measured
startup cost has a recorded before and after on the same machine.

### F-315, Word tracked-change markup print view (L)
An opt-in revision view that paints tracked changes the way Word's Save as PDF
does with all markup shown: per-author insertion and deletion colours,
underline and strikethrough, change bars and moved text. The default
accepted view and every hash baseline stay unchanged.
**Depends on**: F-313.
**Test gate**: golden. Benchmark documents with tracked changes and no comments
match their Word PDFs within the recorded tolerance, and default output is
byte identical to before this story.

### F-316, Word comment and revision balloon pane (L)
The markup pane Word draws when comments or formatting revisions are present:
page content scaled into the reduced area, comment and formatting balloons on
the right and their connector lines. Builds on the F-315 view.
**Depends on**: F-315.
**Test gate**: golden. Benchmark documents with comments match their Word PDFs
within the recorded tolerance, including the balloon geometry.

### F-317, Benchmark pagination and layout fidelity wave (L)
Group the lowest-scoring clean documents into root-cause clusters such as page
breaks, table splits, spacing and font substitution. Fix the largest clusters.
Every fix must also hold on the F-197 Word SSIM harness, so the work does not
overfit one Word build and one scorer.
**Depends on**: F-313.
**Test gate**: regression. The page-count mismatch rate and the clean-document
median both improve on the F-313 baseline, with no F-197 regression and every
hash delta declared.

### F-318, Benchmark release, adapter update and README badge (M)
Prepare the stable family release that carries F-314 through F-317. Propose
the benchmark adapter change that passes the markup view, request a rerun, and
add the README badge chosen from the Issue 377 options. Publication itself
stays with `/release` and its separate final approval.
**Depends on**: F-314, F-315, F-316, F-317.
**Test gate**: regression. The prepared release passes the full gate, and the
F-313 loop on the release candidate records the expected ranking before the
rerun request.

---

## Milestone 21, Presentation depth (about 12 weeks)

**Goal**: take the existing PowerPoint family beyond static business slides
while preserving a bounded, testable rendering contract.

The milestone covers modern PresentationML capabilities that already share the
OPC, DrawingML, chart, layout, media, security, and rendering foundations. It
does not add the legacy binary `.ppt` format. Executable VBA, ActiveX controls,
and arbitrary embedded objects remain inventory and preservation surfaces.

**End-of-milestone gate**: one representative modern deck round-trips its
comments, sections, authentic pinned-resource SmartArt, media, animation
timeline, signatures, and package variant without repair. Its static frames,
animated export, notes, and handouts
match the pinned PowerPoint 16.104 oracle at their declared fidelity boundaries.
An embedded manifest pins the no-repair signed canonical source, its exact
observed active file name, and its four directly bound outputs. The release
oracle consumes only the captured bundle from a configured directory. An
ignored macOS reference-only writer owns access to external authentic SmartArt
resources. The portable source-built signature proof has byte-identical
non-signature parts and relationships. One shared assertion applies the full
package, collaboration, section, media, playback, timing, signature, slide, and
SmartArt semantic contract to both exact source bytes and their save/reopen
result. Authentic mode rejects unsupported SmartArt fallback. All three static
pages and the three aligned movie samples require exact normalized token
cardinality and order, all non-media ink within 6 pixels at 150 DPI, and at
least 0.45 SSIM per complete ink region after masking only the page-one
audio-poster rectangle. The third static page must prove the complete SmartArt
graph and relationships plus visible three-node SmartArt text and ink. Notes
and handout page sizes are recorded absolutely. Notes require exact per-page
tokens and bounded monochrome-band cardinality. Corresponding semantic notes
components compare by normalized size within 0.06 and ink occupancy within
0.35. Placement is not equated across different notes masters and page sizes.
Handout text and thumbnail geometry compare in normalized coordinates within
0.05 of one page dimension.

### F-213, Animation and transition timing model (L)
Typed timing nodes, sequences, parallel groups, triggers, entrance and exit
effects, motion paths, transitions, and morph metadata. Unsupported timing
extensions remain relationship-complete raw XML.
**Test gate**: round-trip. The corpus timeline parses into the declared model,
serializes in schema order, and preserves every unsupported sibling.

### F-214, Timeline evaluation and transition rendering (L)
Evaluate supported timing trees into deterministic frame states and render
entrance, exit, emphasis, motion-path, ordinary transition, and bounded morph
effects without changing static slide rendering.
**Depends on**: F-213.
**Test gate**: differential. Pinned timestamps match the PowerPoint frame oracle
within the declared geometric and pixel tolerances.

### F-215, Audio and video package model (L)
Read, write, add, replace, extract, and remove linked or embedded audio and
video with poster frames, trim ranges, volume, looping, and playback triggers.
Unsupported codecs remain packaged and diagnosable.
**Test gate**: round-trip. Media bytes, relationships, playback settings, and
unsupported metadata survive save and reopen without duplication.

### F-216, Media poster and playback rendering (M)
Render poster frames and deterministic media placeholders in static output,
then expose synchronized media events to animated exporters. The library does
not decode a codec unless a named bounded backend supports it.
**Depends on**: F-214, F-215.
**Test gate**: golden. Static poster output and timestamped playback state match
the source-built oracle fixtures.

### F-217, Presentation collaboration and navigation model (L)
Typed comments and replies, slide sections, slide numbers, dates, footers,
notes headers, and handout settings with ordered mutation and preservation.
**Test gate**: round-trip. Every collaboration and navigation object survives
reordering, mutation, save, and reopen with its relationships intact.

### F-218, Embedded object and macro inventory (L)
Safe inventory, extraction, replacement, and removal for OLE objects, ActiveX
controls, and VBA projects. Executable content is never run, and signatures
are invalidated or preserved according to an explicit mutation policy.
**Test gate**: regression. Inventory reports exact hashes and relationships,
safe removal leaves a valid deck, and ordinary edits do not alter retained
payload bytes.

### F-219, SmartArt typed model (L)
Model diagram data, layout, style, colour, text, and relationship ownership for
the bounded SmartArt corpus while preserving unsupported algorithms.
**Test gate**: round-trip. Supported nodes remain editable and unsupported
diagram parts remain byte-preserved after unrelated mutations.

### F-220, SmartArt layout and rendering (L)
Resolve the six pinned authentic list, hierarchy, cycle, relationship, matrix,
and pyramid programs through bounded private instruction evaluation and the
shared DrawingML paint and text engines. The exact three-node `cycle1` resource
uses a private PowerPoint 16.104 compatibility profile that rejects any
identity, resource SHA-256, instruction, or node-count variation.
**Depends on**: F-219.
**Test gate**: differential. The common-source PowerPoint corpus retains exact
ownership, diagnostics, dimensions, and provenance, stays within 1 point for
shape bounds and 3 points for ordered text ink metrics, and reaches at least
0.90 symmetric text-masked non-text SSIM for every family.

### F-221, Presentation encryption and signatures (M)
Expose password-based read and write plus signature inspection, verification,
creation, and invalidation policy through the Presentation facade by reusing
the shared package security implementation.
**Depends on**: F-169, F-170, F-171, F-172.
**Test gate**: integration. Pinned PowerPoint opens encrypted output, signature
verification matches the trusted certificate fixtures, and mutation never
leaves a signature falsely reported as valid.

### F-222, ODP read and write (L)
Import and export slides, ordinary rectangles and text boxes, tables, embedded
images, slide names, and speaker notes through a declared OpenDocument fidelity
boundary. Charts, transitions, media, animation, SmartArt, and unsupported
appearance semantics produce stable diagnostics.
**Depends on**: F-214, F-215, F-217, F-220.
**Test gate**: differential. Source-built ODP and PPTX conversions match the
pinned LibreOffice structural and render records in both directions.

### F-223, Modern presentation package variants (M)
The native facade maps the six exact PPTX, PPTM, POTX, POTM, PPSX, and PPSM
main-part content types to `PresentationPackageClass`. Ordinary saves retain
the opened class. Output-specific conversion changes only the staged main
override, preserves opaque executable payloads and relationships, and records
retained package signatures as invalidated. Binary `.ppt` remains out of
scope.
**Depends on**: F-218.
**Test gate**: round-trip. PPTM, POTX, POTM, PPSX, and PPSM fixtures reopen in
their original package class with preserved executable payloads.

### F-224, HTML slide content import (L)
The native `rpptx` facade projects a bounded HTML5 and CSS subset into fresh,
editable slide shapes, formatted text, tables, caller-supplied images, and
links. Explicit absolute geometry, supported cascade semantics, stable DOM-path
diagnostics, and closed resource limits define the conversion boundary. The
candidate is serialized, reopened, and validated before publication. Browser
layout, scripts, external fetching, transforms, and unsupported CSS remain out
of scope and diagnostic.
**Depends on**: F-110, F-112.
**Test gate**: differential. Source-built HTML matches the browser reference at
the declared structure, text, one-pixel geometry, and 0.95 full-image luminance
SSIM boundary after save and reopen with Google Chrome 152.0.7977.65.

### F-225, PDF page content import (L)
Import PDF pages as either preserved page graphics or a bounded editable subset
of text, raster images, nonzero paths, and URI links. Strict bounded parsing,
CropBox and rotation normalization, equal effective page sizes, deterministic
font resolution, and transactional save, reopen, and validation define the
conversion boundary. Font substitution and unsupported PDF operators remain
explicit ordered diagnostics. Editable dash arrays require strictly positive
members and phase zero or an exactly representable dash boundary. Zero members,
interior phases, and positive members that convert to a zero DrawingML stop
diagnose and omit affected strokes until valid dash state or graphics-state
restore. JavaScript, encryption, malformed graphs, and declared resource-limit
failures are rejected.
**Depends on**: F-109, F-110, F-111.
**Test gate**: differential. Pinned PDF pages preserve page geometry and match
the source render at the declared Poppler 26.01.0, 150 DPI, exact-dimension,
and 0.995 raw full-image luminance SSIM boundary. The editable subset retains
text and link mappings. Geometry, one-pixel imported geometry, text, link, and
fill mutations prove the final predicate remains sensitive.

### F-226, Notes and handout export (M)
Render relationship-resolved speaker notes and all six audience handout grids
to deterministic PDF and PNG. Notes pages use `notesSz`, master-first overlay,
vector slide thumbnails, exact placeholder ownership, and typed slide numbers,
dates, headers, and footers. Handouts preserve the handout master below
aspect-fitted, clipped, bordered, and numbered thumbnails. The three-up layout
adds ruled writing space.
**Depends on**: F-217.
**Test gate**: source-built deterministic regression. Noncanonical relationship
targets, cross-scope id collisions, absent notes, placeholder ambiguity, all six
layouts, exact vector geometry, PDF text and page count, PNG dimensions and
pixels, 1.01-point sensitivity, and source-byte preservation pass. The 49-entry
render hash manifest remains unchanged.

### F-227, Animated GIF and video export (L)
Sample deterministic timeline states into animated GIF and a bounded video
backend with explicit frame rate, duration, resolution, transition, and media
fallback policy.
**Depends on**: F-214, F-216.
**Test gate**: golden. Frame hashes, timestamps, loop behavior, and output
dimensions match the reviewed manifest on two machines.

---

## Milestone 22, Word depth (about 9 weeks)

**Goal**: complete the modern WordprocessingML features already identified as
valuable without opening a legacy document-format programme.

The milestone deepens modern DOCX, DOCM, DOTX, and DOTM workflows. Binary
`.doc`, Word 2003 XML, and other pre-OOXML formats remain permanent non-goals.
Macro projects and embedded executable content are preserved and inspectable,
never executed.

**End-of-milestone gate**: a representative modern document authors and renders
equations, rebuilds fields and a table of contents, performs advanced merge and
comparison, inventories embedded content, and round-trips its modern package
variant without losing unsupported XML or executable payloads.

### F-228, OfficeMath model and authoring (L)
`rdocx-oxml` owns one Transitional OfficeMath tree for inline and display
equations, runs, fractions, scripts, radicals, matrices, limits, n-ary
operators, delimiters, accents, and document-wide math defaults. The native
`rdocx` facade exposes source-ordered borrowing, indexed mutation, bounded
authoring, and relationship-resolved settings access. Prefix aliases are read
by expanded name, fixed `m:` output is schema ordered, unsafe namespace
collisions fail closed, and unsupported or legacy content remains raw.
**Test gate**: round-trip.
`officemath_corpus_parses_mutates_saves_and_reopens_without_losing_supported_or_raw_siblings`
covers every supported expression plus opaque root, property, and argument
siblings through mutation and reopen.

### F-229, OfficeMath layout and PDF rendering (M)
Lay out supported equations through the shared font and page-frame boundary
with baseline, stretch, delimiter, and operator sizing. The Word engine lowers
the typed tree to shared groups, text, lines, and paths, carries optional global
math defaults through `LayoutInput`, and keeps existing top-aligned group
behavior when no baseline is present. Deterministic rendering uses bundled
Caladea and a source-built Word PDF oracle. Tagged-PDF math semantics remain
outside this story.
**Depends on**: F-228.
**Test gate**: golden. Equation baselines and glyph geometry match the pinned
Word 16.104 PDF oracle within 1.0 point, and the complete 150 DPI page meets the
declared luminance SSIM floor.

### F-230, MathML and LaTeX conversion (M)
The native `rdocx` facade imports and exports the supported normalized
OfficeMath subset through bounded Presentation MathML and LaTeX converters.
Four free functions return the existing `MathArgument` tree or canonical text
with stable ordered loss diagnostics. MathML uses expanded W3C names, accepts
`mfenced` on input, and emits explicit fences. LaTeX uses a local bounded
recursive-descent parser. Python, WASM, and CLI surfaces remain unchanged.
**Depends on**: F-228.
**Test gate**: differential.
`mathml_and_latex_conversion_matches_pinned_pandoc_texmath_trees` checks
source-built equations structurally in both directions against exact Pandoc
3.10 and records its intentional wrapper divergences.

### F-231, Extended field evaluation (L)
Evaluate TOC, TC, formula, mail-merge control, and barcode fields while
retaining unavailable field instructions and cached results.
**Depends on**: F-161, F-162.
**Test gate**: differential. Supported field results match the pinned Word
values, and unsupported instructions remain intact with diagnostics.

### F-232, Dynamic table of contents rebuild (L)
Rebuild an existing TOC from headings, custom styles, outline levels, TC
entries, bookmarks, and page numbers without replacing its unrelated field
formatting.
**Depends on**: F-154, F-231.
**Test gate**: differential. Heading, style, and TC mutations produce the same
entries, links, levels, and page numbers as the pinned Word update.

### F-233, Advanced mail merge (L)
Add merge regions, nested records, multiple named data sources, images,
document fragments, and caller-provided formatting hooks to the existing merge
engine.
**Depends on**: F-166.
**Test gate**: regression. Nested source-built records generate the expected
ordered paragraphs, lists, tables, images, and formatting without stale fields.

### F-234, Full-story document comparison (L)
Extend comparison through headers, footers, comments, fields, text boxes,
footnotes, endnotes, and formatting while preserving story order and source
mappings.
**Depends on**: F-167.
**Test gate**: differential. The pinned document pairs produce the same
insertions, deletions, moves, and story placement as Word at the declared
boundary.

### F-235, Comparison granularity and ignore policy (M)
Add character and word granularity plus explicit ignore rules for formatting,
whitespace, fields, comments, and selected stories.
**Depends on**: F-234.
**Test gate**: regression. Each policy changes only the declared comparison
records and remains deterministic under repeated runs.

### F-236, Embedded object and macro inventory (L)
Inventory, extract, replace, and remove embedded objects, VBA projects, and
their signatures without executing payloads or weakening package preservation.
**Depends on**: F-171, F-172.
**Test gate**: regression. Inventory hashes and relationship paths remain
stable, safe removal leaves a valid document, and unrelated edits preserve
payload bytes.

### F-237, Forms, glossary, and building blocks (L)
Typed inventory and bounded mutation for legacy form fields stored inside
modern OOXML, glossary entries, AutoText, and building blocks. This does not
add a binary `.doc` reader.
**Test gate**: round-trip. Supported entries remain editable and every
unsupported subtree survives unrelated document edits.

### F-238, Flat OPC and modern Word package variants (M)
Read and write Flat OPC plus DOCM, DOTX, and DOTM while preserving package
identity, macros, templates, relationships, and content types. Word 2003 XML
and binary `.doc` remain out of scope.
**Depends on**: F-236, F-X077, F-X079.
**Test gate**: round-trip. Each modern package class reopens without repair and
retains its executable payload and template semantics.

### F-239, MHTML import and export (M)
The native Word facade converts its supported document surface to and from one
bounded `multipart/related` MHTML entity. Import resolves only unique contained
Content-ID and Content-Location resources, never fetches external content, and
publishes after DOCX save and reopen. Export is deterministic, deduplicates
equal image bytes, reparses before publication, writes paths atomically, and
reports stable loss diagnostics.
**Depends on**: F-178.
**Test gate**: differential. Source-built MHTML and DOCX conversions preserve
body order, formatting, tables, lists, images, links, and declared loss records
against Microsoft Word 16.104 build 16.104.25121423.

---

## Milestone 23, From-scratch business documents (about 22 weeks)

**Goal**: generate the five private proposal and order-form references from
`Document::new()` through the public `rdocx` facade. The generation path uses no
base DOCX, caller-supplied raw XML, direct `rdocx-oxml` mutation, or LibreOffice
field-update pass.

The first sprint is an evidence-gathering and planning boundary. Its audit owns
the final capability matrix and the remaining M23 and M24 work. Client
documents, extracted parts, and rendered pages stay in a private ignored
directory. Only sanitized source-built fixtures and non-identifying requirements
may be tracked.

**End-of-milestone gate**: all five private references are generated from a
blank public facade, reopen without repair, match the required package
semantics, and meet the reviewed deterministic visual thresholds. Repeated
generation produces identical DOCX bytes, and no generated document reports an
unexplained preservation-only fallback.

### F-240, Modern DOCX completeness audit and private corpus matrix (L)
Audit every modern DOCX capability across create, read, mutate, remove,
save-reopen, story placement, layout, rendering, determinism, bindings, and
diagnostics. The closed matrix contains 85 stable rows and maps the five private
documents only as anonymous, non-identifying capability families. The audit
found no duplicate scope, missing owner, dangling dependency, dependency cycle,
or scheduling conflict in F-243 through F-310. Their boundaries, sizes, and
dependencies remain authoritative. The current plan places them in S71 through
S75, S86, S89 through S91, S95.2 through S95.4, and S99 through S101.
**Capability matrix owner**: `docs/hld/02-scope-and-non-goals.md`, "Modern DOCX
capability matrix".
**Test gate**: regression. Every in-scope matrix row has evidence, an owner
story, an explicit preservation boundary, or a permanent non-goal, and every
roadmap duplicate or dangling dependency is rejected.

### F-241, Public authoring conformance harness (L)
Build the reusable source-built and private-corpus harness for public-facade
generation, package comparison, save-reopen checks, deterministic rendering,
and unsupported-content diagnostics. Private client inputs and outputs remain
ignored, and tracked fixtures contain no identifying text, media, or extracted
package bytes.
**Depends on**: F-240.
**Test gate**: differential. A sanitized representative fixture proves every
gate locally, while missing private inputs report a clear skip rather than
weakening required private-corpus mode.

### F-242, Root README product and capability overview (M)
Simplify the root README into a current product entry point with major feature
categories, an evidence-based comparison with common alternatives, the
authoring and preservation distinction, and a concise roadmap. Detailed status
continues to live in the canonical backlog and sprint plan, and every public
feature story updates the summary when its classification changes.
**Depends on**: F-240.
**Test gate**: regression. README examples compile, links resolve, version
requirements match manifests, and every capability claim maps to the approved
matrix.

### F-243, Word-compatible fresh package profiles (L)
`Document::new()` creates a deterministic Word-compatible DOCX package.
`Document::new_with_profile` selects minimal or Word-compatible DOCX, DOCM,
DOTX, and DOTM graphs that own their declared parts, content types,
relationships, and package metadata without copying a template. Macro-capable
profiles do not invent VBA, and minimal output remains explicit.
**Depends on**: F-240.
**Test gate**: round-trip. Each profile saves, reopens with the same identity,
and passes strict package validation and the pinned no-repair check.

### F-244, Corpus settings and document properties (L)
Author the settings, core properties, application properties, custom
properties, document variables, compatibility facts, and defaults required by
the private corpus. The bounded settings set is compatibility settings, default
tab stop, character spacing control, document variables, and theme font
languages. Values are typed, deterministic, and removable through the public
facade. Core, application, and custom properties use relationship-resolved
package parts with selective custom-property and whole-part removal.
**Depends on**: F-243, F-249.
**Test gate**: round-trip. Every authored value survives save and reopen, and
removal deletes only its owned package content.

### F-245, Corpus themes, font tables, and embedded fonts (L)
The native facade creates and selects the shared DrawingML theme, language
defaults, font-table records, font relationships, and licensed embedded-font
parts required by the private documents. Font embedding accepts caller bytes
only after explicit authorization, preserves the exact license identity, and
uses the caller's OOXML font key for deterministic obfuscation and layout.
**Depends on**: F-243, F-249.
**Test gate**: differential. Public-authored theme and font resolution matches
the pinned Word references in deterministic layout without system-font input.

### F-246, Corpus style authoring (L)
Create, update, remove, and resolve the paragraph, character, and table styles
used by the private corpus, including defaults, inheritance, linked and next
styles, and conditional table regions. Style references are validated before a
transaction publishes.
The native facade uses fallible create, update, default-selection, removal, and
validation operations over one staged style graph. Parser and serializer
support includes the style UI and locking flags in schema order while retaining
unmodelled XML.
**Depends on**: F-243, F-245.
**Test gate**: differential. The source-built style graph resolves to the same
effective formatting and visible output as the sanitized Word oracle.

### F-247, Complete numbering level and instance model (L)
Model and author full numbering levels and instances, including level text,
suffix, alignment, indentation, marker properties, legal numbering, restart
controls, level overrides, and start overrides. Imported paragraph-style links
are typed, inspectable, and preserved. Their two-sided mutation belongs to
F-248. The public format type accepts the complete standard set, including
`none`, without requiring raw XML. Definition and instance CRUD validates the
complete candidate graph before publishing.
**Depends on**: F-243, F-249.
**Test gate**: round-trip. Every typed level and override survives save and
reopen with schema-correct order and reports no unmodeled properties when
created solely through the public API.

### F-248, Style-linked numbering, counters, TOC, and REF (L)
The native facade provides atomic link and unlink operations that write the
numbering-level style link and the style's numbering properties together.
Result-local counters are keyed by concrete instance and level and cover
continuation, overrides, restarts, table cells, sections, suppression through
`numId` zero, numbered TOC entries, and numbering-aware REF switches. Distinct
concrete instances start independently, including when they share an abstract
definition. This is an intentional divergence from the captured Word 16.112.3
shared-definition behavior.
**Depends on**: F-246, F-247.
**Test gate**: differential. Three-level numbered headings inside and outside
tables match Word 16.112.3 in body text, TOC entries, cross-references, and
restart behavior. Twenty-seven exact Word records and three normalized TOC
records are the semantic authority. The two-page 150 DPI Word PDF oracle
requires at most one pixel of raster dimension difference, at least 0.95 paired
ink coverage, at most 0.08 normalized ink bounding-edge delta, at most 0.27
total variation across a 32-region ink distribution, and at most 0.04 row or
column projection distance on every page. A synthetic five percent shift must
exceed the projection threshold. The recorded minimum coverage is 0.983131.
The recorded maximum edge delta is 0.062144, the maximum distribution delta is
0.257661, and the maximum projection distance is 0.038314. The recorded minimum
synthetic-shift distance is 0.049960.

### F-249, Deterministic package identifier allocation (M)
The Word facade owns deterministic allocation for relationships, bookmarks,
comments, drawings, numbering definitions, numbering instances, parts, and
content types. Category scopes remain independent, relationships are scoped by
source part, and allocation follows final recursive document order. Package
open rejects duplicate normalized part names, content-type identities,
relationship identifiers, and typed or preserved XML definitions. Mutations
and serialization publish only a complete staged candidate.
**Depends on**: F-243.
**Test gate**: regression. Equivalent construction orders produce the declared
stable identifiers, repeated saves are byte-identical, and collision or
overflow failures are atomic.

### F-250, Ordered mutable section facade (L)
The native facade exposes every paragraph-level and schema-final section owner
in document order through concrete immutable and mutable handles. Handles carry
their ordinal and final-owner identity, inspect orientation, and retain complete
property access. Mutable handles normalize page dimensions for orientation
changes and configure first-page behavior. Total lookup, insertion, and removal
stage the complete document and package without a second section tree. Removal
preserves effective same-variant header and footer inheritance, body order, and
unmodelled XML, and prunes only unreachable facade-owned related stories.
**Depends on**: F-249.
**Test gate**: round-trip. A portrait, landscape, portrait document retains
three ordered sections and proves each independent or inherited story variant,
relationship type, target, and content after mutation, save, and reopen.

### F-251, Complete section and page geometry (L)
The ordered section handles read and author M23 page size, orientation, margins,
gutter, equal-width columns, page-number start, header and footer distance,
title-page state, and break type through checked atomic setters. Legacy
final-section document setters remain unchecked and infallible. The OXML model
authors only `w:pgNumType/@w:start`, preserves number format, chapter style,
chapter separator, and unsupported children for M24, and replays raw children
at schema and repeated-reference boundaries. Distinguishable references follow
their value. Indistinguishable equal duplicates use a deterministic source
ordinal without changing the public `Vec<HdrFtrRef>` fields. Pagination keeps
physical and displayed page identities separate, substitutes PAGE from the
displayed value, and continues final-section numbering onto endnote pages.
**Depends on**: F-250.
**Test gate**: differential.
`mixed_orientation_sections_match_word_geometry_and_page_numbers` matches
Microsoft Word 16.112.3 build 16.112.26083020 for three exact page geometries,
physical identities, and displayed PAGE values.

### F-252, Rich per-section headers and footers (L)
The native facade creates, links, unlinks, inherits, replaces, and removes
default, first, and even header and footer stories per section. Effective
lookup follows same-type inheritance and reports the source section. Removal
authors an explicit empty story, while inheritance removes the direct
reference. Unlink and replacement clone the complete part-local relationship
set, rebase internal targets, and freshen drawing identities. Each story accepts
paragraphs, tables, fields, links, images, drawings, and nested supported
content through the common public container operations. First-page creation
enables `titlePg`, and even-page selection has an explicit document setting.
**Depends on**: F-250, F-253.
**Test gate**: differential.
`section_header_footer_variants_match_word_width_and_inheritance` matches
Microsoft Word 16.112.4 build 16.112.26090911 across nine pages at three exact
widths and proves default, first, and even selection through direct, inherited,
and replaced stories.

### F-253, Container-neutral story editing (L)
The native Word facade provides one public content-location and mutation model
for the body, table cells, headers, footers, ordinary notes, comments, and text
boxes. Deterministic owner and item traversal exposes paragraphs, tables,
controls, fields, drawings, and preserved nodes over existing typed and package
sources without introducing a second document tree. Checked text mutation
resolves an operation-scoped location on a staged package and leaves the
document unchanged on every location or serialization failure.
**Depends on**: F-240.
**Test gate**: integration. One generic mutation visits and edits the same
supported content shape in every story with identical error behavior.

### F-254, Generic insert, move, clone, and remove operations (L)
The native Word facade performs transactional insertion, removal, cloning, and
same-owner movement of direct story content through owned `ContentFragment`
values. Existing destinations use canonical actual-item locations that resolve
to direct owner children. `ContentLocation::end` represents the boundary after
final direct content, including empty and self-closing owners, and stays before
body section properties. Clones allocate fresh document identities.
Relationship-bearing fragments require the unchanged owner scope. Invalid,
stale, cross-owner, ambiguous, or structurally incomplete operations leave the
document unchanged.
**Depends on**: F-253, F-249.
**Test gate**: regression. Interleaved operations across body and cell content
preserve exact order, references, and untouched raw XML.

### F-255, Part-scoped assets, links, and relationships (M)
The native Word facade resolves image, hyperlink, chart, and ordinary related
content through an explicit OPC owner rather than a conventional main-document
path. Public story-scoped picture and hyperlink insertion, relationship lookup,
and internal relationship validation use checked `StoryId` owners. Cells and
text boxes inherit the containing part. Header, footer, note, and comment
stories use their resolved related parts. Staged serialization reconciles live
relationship occurrences, preserves same-owner shared references, assigns each
authored picture occurrence a global drawing identity, and publishes only a
validated reopened candidate.
**Depends on**: F-253, F-249.
**Test gate**: round-trip. Equal content in body, header, footer, note, and text
box stories resolves only through its correct owner relationships.

### F-256, Transactional cross-document fragment import (L)
The native facade imports a nonempty half-open main-body selection while
remapping selected styles, numbering, bookmarks, comments, media, drawings,
charts, embedded workbooks, fields, and recursive internal relationships.
Caller-selected equivalent reuse or renaming is deterministic for styles,
numbering, and related parts. Exact retained body and comment XML remains
package-authoritative, and unsupported, external, dangling, malformed,
split-range, or exhausted dependencies abort without changing the destination.
**Depends on**: F-246 through F-255.
**Test gate**: regression. A dependency-rich fragment imports twice without
collisions and reopens with every reference resolved.

### F-257, Complete M23 table authoring (L)
The public native table facade authors auto, fixed, and percentage width modes,
alignment, indentation, layout, shading, aggregate and individual borders,
cell margins, complete active grids, and style-look flags. Checked mutation
validates units, colors, grid omissions, spans, coverage, and overflow before
publication. Grid replacement synchronizes table, column, and covering-cell
widths. Invisible borders remain explicit modeled values rather than absence
inferred by convention, and unrelated producer XML remains exact.
**Depends on**: F-253.
**Test gate**: differential. `m23_layout_and_data_tables_match_word` proves the
sanitized layout and data-table XML semantics, column geometry, reviewed
pagination record, and deterministic rendering. Companion regressions prove
complete typed reopen and failure atomicity.

### F-258, Complete M23 row and cell authoring (L)
The native facade authors checked exact and minimum row heights, explicit
repeating-header and split toggles, row alignment and conditional regions,
grid omissions, horizontal and vertical merges, per-cell borders and margins,
width, shading, vertical alignment, six text directions, conditional regions,
wrapping, and checked nested tables. Topology changes reconcile only untouched
empty cells and publish only a complete validated table. Aliased modeled
properties remain readable, foreign same-local children remain raw, and
unrelated property and border-extension slots remain exact.
**Depends on**: F-257, F-X100.
**Test gate**: differential. `m23_nested_rows_and_cells_match_word` proves the
sanitized nested-table property matrix, canonical schema order, typed reopen,
merge topology, and deterministic rendering. Companion regressions prove
failure atomicity and exact producer XML preservation.

### F-259, Container measurement and equal-height layout (M)
Measure supported paragraphs and tables at a caller-supplied width using the
same deterministic fonts and layout rules as whole-document pagination. The
owned `ContentMeasurement` reports fractional point height and ordered layout
diagnostics. `Document::measure_content` accepts an existing checked
`ContentLocation`, positive `Length` width, and `RenderOptions`. It resolves one
paragraph or table, builds the ordinary layout input, and runs the production
paragraph or recursive table path through a fresh deterministic engine without
pagination, mutation, or cache publication. Callers round upward at the twip
boundary before applying an equal minimum row height.
**Depends on**: F-257, F-258.
**Test gate**: regression. Two independently measured nested tables align to
the same final row height and match whole-document layout. Companion coverage
proves wrapping, margins, borders, spans, ordered diagnostics, checked failure,
byte purity, and deterministic-cache purity.

### F-260, Ordered run content authoring (L)
Author tabs, line, page, and column breaks, drawings, fields, symbols, and text
inside one run while preserving mixed-content order. Existing formatting
setters operate on the run without replacing non-text children. Fields are
normalized to schema-valid paragraph children on write, with the direct run
properties copied to the cached result and each surrounding physical run.
**Depends on**: F-253.
**Test gate**: round-trip. A run containing every supported child reopens in
the same order and renders each break and tab at the expected position.

### F-261, Rich HTML fragments in arbitrary containers (L)
`Document::insert_html_fragment` inserts bounded inline and embedded CSS,
nested lists, tables, data-URI images, links, and exact-key explicit image
resources at a checked body, cell, header, or footer `ContentLocation`. The
owned result returns a refreshed story identity, direct range, and ordered
diagnostics. Destination-scoped numbering, media, relationships, and drawing
identifiers publish atomically after reopen. No external resource is fetched.
**Depends on**: F-253 through F-260.
**Test gate**: differential. The supported fragment subset produces equivalent
Word content and rendering in body, cell, header, and footer containers.

### F-262, Corpus drawings, text boxes, and watermarks (L)
`PictureOptions` authors inline and floating images with crop, size, relative
position, wrapping, distances, z-order, and behind-text control. Checked story
text boxes carry rotation and all three supported text directions in a WPS
primary branch with a self-contained VML fallback. Section-aware text
watermarks target one header variant without changing caller-owned parity
settings. Every mutation publishes only after save and reopen. Raw header XML
is not used by the generator.
**Depends on**: F-252, F-255, F-260.
**Test gate**: differential. Every private-corpus drawing and watermark matches
the reviewed Word geometry and compatibility structure. Companion exact XML,
relationship, option-matrix, header-selection, and rollback tests cover the
portable gate when Word GUI automation is unavailable.

### F-263, Layout-backed fields and M23 corpus gate (L)
Materialize PAGE, NUMPAGES, PAGEREF, and supported TOC caches from deterministic
layout, including numbered headings inside table cells. The native and Python
operations publish atomically and return an owned report with separate field
counts and ordered diagnostics. Build all five private documents through pure
Rust public `Document::new()` programs, rerun each generator for exact byte
determinism, and enforce package, semantic, visual, repair, and no-runtime-
fallback acceptance.
**Depends on**: F-241 through F-262.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/93>.
**Test gate**: differential. Required private-corpus mode passes all five
references without LibreOffice post-processing, raw XML, or source-template
access at generation time.

---

## Milestone 24, Modern DOCX authoring completeness (about 44 weeks)

**Goal**: close the modern, non-executable DOCX authoring surface after the
private corpus proves the architecture. Every in-scope capability is created,
read, mutated, removed, saved and reopened through public APIs, placed in every
valid story, rendered where the product claims rendering, and classified across
native, Python, WASM, and CLI surfaces.

Binary `.doc`, Word 2003 XML, VBA execution, ActiveX execution, OLE application
execution, hosted add-in execution, Microsoft cloud services, and undocumented
Word layout parity remain permanent non-goals. Their modern-package payloads
may be preserved, inventoried, attached, extracted, replaced, removed, and
diagnosed without execution.

**End-of-milestone gate**: the approved capability matrix has no unexplained
partial row. A broad source-built document and the pinned Word corpus pass
strict and transitional validation, public authoring, mutation, save-reopen,
deterministic layout and rendering, accessibility, package preservation, and
binding-parity checks without Word repair.

**Tracked human action**: Word GUI capture is not available on the development
machine, so the "without Word repair" confirmation is performed by hand at this
gate and recorded as performed or not performed. No automated story test
depends on it, and no gate skips in its absence.

### F-264, Complete paragraph property authoring (L)
Expose the full supported paragraph-property model through public setters and
readers, including logical indentation, automatic spacing, borders, shading,
tabs, pagination, frames, outline, direction, and paragraph-mark properties.
The paragraph grammar owns `w:divId` and its paragraph accessor, while F-270
owns the matching `CT_WebSettings` projection. It also owns ordered attribute
retention on `CT_BorderEdge`, which F-269 consumes for page borders.
Positioned frame placement is layout work this story does not build, so the
`DOCX-030` layout and render columns stay partial.
**Depends on**: F-253.
**Test gate**: round-trip.
`every_public_paragraph_property_reopens_and_preserves_unrelated_xml` proves
every public-authored paragraph property reopens as modeled content and
preserves unrelated producer XML.

### F-265, Complete run property and inline authoring (L)
Expose full run fonts, theme references, colors, complex-script formatting,
shading, effects, language, symbols, special characters, and ordered inline
content. Explicit-font replacement has a documented theme-clearing policy.
The story also owns the `w:rFonts`, `w:color`, and `w:shd` theme-attribute
sweep, and it gives `rdocx_oxml::theme::apply_tint_shade` its first production
caller without changing its arithmetic. Stroke, relief, character-border,
kerning, and fitted-text rendering is layout work this story does not build, so
the `DOCX-032` layout and render columns stay partial.
**Depends on**: F-260.
**Test gate**: differential. Effective run formatting and inline ordering match
the pinned Word reference across save, reopen, and render.

### F-266, International and vertical typography (L)
Author and render bidirectional, East Asian, complex-script, vertical, ruby,
phonetic, emphasis-mark, character-grid, and locale-sensitive text behavior.
**Depends on**: F-264, F-265.
**Test gate**: golden. Mixed Arabic, Hebrew, Korean, Japanese, and Latin pages
match the pinned deterministic geometry and reading order.

F-266 is split into the three implementation stories below. The parent closes
only after every child closes. The split was taken in the S74 consolidated
design round, because the six work groups separate cleanly and the bundled
font decision belongs to the first child alone.

### F-266a, Script identity and font slot resolution (L)
Hangul and Kana script identity, `w:rFonts` script-slot font resolution, the
East Asian and complex-script theme references, and the bundled deterministic
Hebrew, Korean, and Japanese subset faces.
**Depends on**: F-264, F-265.
**Test gate**: golden.
`mixed_script_page_matches_the_pinned_geometry_and_reading_order` pins the
mixed Arabic, Hebrew, Korean, Japanese, and Latin page geometry and reading
order in deterministic font mode.

Two boundaries are recorded rather than closed here. Shaping does not cross a
`w:r` boundary, so one Arabic word split across two runs loses its joining
forms, because Word multilingual reassembly requires every shaped span to stay
inside the inline item it came from. Lifting that is a redesign of the
reassembly contract and belongs to its own story. Separately, a paragraph on
the rich shaping path cannot enter the paragraph block cache, which now
includes Korean alongside Arabic, Hebrew, and CJK.

### F-266b, Ruby and emphasis marks (L)
`w:ruby` typed paragraph content with its base and phonetic lines, and `w:em`
emphasis marks projected into layout.
**Depends on**: F-266a.
**Test gate**: golden.
`ruby_and_emphasis_page_matches_the_pinned_geometry_and_reading_order` pins the
ruby and emphasis page and asserts the F-266a digest is unmoved.

`w:ruby` models `w:rubyPr`, `w:rt` and `w:rubyBase` in
`crates/rdocx-oxml/src/ruby.rs`, reusing `CT_R` for both lines rather than
introducing a second run grammar. The base runs live in the paragraph's own run
list behind a recorded span, so text extraction, search and redaction see the
base and never the phonetic line. `w:em` was already modeled by F-265, so this
story adds its render projection alone.

Two limits are recorded rather than closed here. An annotated span is one
unbreakable inline item, so a ruby never breaks inside its base and an
emphasis-marked run breaks only at the whitespace it was split on. A marked run
also leaves the rich shaping path, which costs nothing for the scripts `w:em`
applies to and would cost a slice of every glyph cluster to avoid.

### F-266c, Character grid and vertical text (L)
`w:eastAsianLayout`, `w:docGrid`, the East Asian paragraph toggles, and the
`w:textDirection` render projection for vertical cell and section text.
**Depends on**: F-266a, F-269.
**Test gate**: golden.
`grid_and_vertical_page_matches_the_pinned_geometry_and_reading_order` pins
the vertical and character-grid page and asserts the earlier digests are
unmoved.

**Delivered**: `CT_SectPr` gains a typed `w:docGrid` at its own `xsd:sequence`
slot, and `w:printerSettings` moves to the slot after it so the producer
children that shared the old raw slot still round-trip byte for byte. The
section grid reaches paragraph and table layout as a threaded value and a cache
key, so a gridded and an ungridded section can never share a cached block.
`lines`, `linesAndChars` and `snapToChars` put line advance on `w:linePitch`,
the last two add `w:charSpace` to every character advance, and `default` stays
off the new arithmetic entirely. `w:eastAsianLayout`, modeled by F-265, gains
its render projection: `w:combine` compresses the run into one base-character
advance inside the `w:combineBrackets` pair, `w:vert` rotates it 90 degrees
within the line, and `w:vertCompress` narrows the rotated run to one advance.
`w:tcPr/w:textDirection` and `w:sectPr/w:textDirection` both lower onto a
same-centre transposed box wrapped in a rotated `Group`, and a rotated cell
contributes the transposed box's measure to its row height. The seven East
Asian paragraph toggles F-264 left raw-preserved are typed on `CT_PPr` with a
public authoring surface, and `w:snapToGrid` gates the grid. The six
line-breaking policy toggles carry no break-opportunity projection, which is
recorded on the DOCX-033 row.

### F-267, Complete table style and conditional formatting authoring (L)
Create and mutate table styles, conditional regions, band sizes, table look,
row and cell conditional selectors, and their paragraph, run, table, and cell
property layers.
**Depends on**: F-246, F-257, F-258.
**Test gate**: differential. Every conditional region resolves and renders like
the pinned Word-authored table.
**Delivered**: `CT_TblStylePr` gains its `w:rPr` and `w:trPr` layers and a
closed `TableStyleRegion` whose declaration order is Word's priority order,
`CT_Style` gains its base `w:trPr` and `w:tcPr`, `CT_TblPr` gains
`w:tblStyleRowBandSize` and `w:tblStyleColBandSize`, and `CT_PPr` gains the
`w:cnfStyle` F-264 handed over raw-preserved. Resolution now flattens the
`basedOn` chain per region before region precedence applies, gives the
horizontal band the higher priority, counts bands by the resolved band size
after the header row or first column, and threads a table-style run layer into
`resolve_run_properties`. The facade gains the typed region parameter, the run
and row layers, per-region removal, a typed read side, `clear_look`, checked
band sizes, a `set_look` that writes the legacy bitmask beside the booleans,
and a paragraph conditional selector. The conditional `w:trPr` is modeled and
round-tripped, and its row geometry moves to F-268a with the DOCX-034 layout
and render columns, which the F-268 parent owns in the capability matrix.
**Tracked human action**: Word GUI capture is not available on the development
machine, so confirming that Word reopens an authored thirteen-region table
without offering to repair it is performed by hand at the Milestone 24
end-of-milestone gate above and recorded as performed or not performed. No
automated story test depends on it, and no gate skips in its absence.

### F-268, Floating and advanced table layout (L)
Author floating table positioning, overlap, bidirectional visual order, complete
width modes, autofit, captions, descriptions, and advanced row-grid behavior.
**Depends on**: F-257 through F-259.
**Test gate**: golden. Fixed, autofit, nested, and floating tables match the
reviewed Word page geometry and pagination.

F-268 is split into the two implementation stories below. The parent closes
only after both children close. The split was taken in the S74 consolidated
design round, to separate the authoring and geometry work from the paginator
float, which is the part that touches the shared obstacle machinery.

### F-268a, Advanced table authoring and geometry (L)
The `w:tblpPr`, `w:tblOverlap`, `w:bidiVisual`, `w:tblCellSpacing`,
`w:tblCaption`, and `w:tblDescription` grammar, the row `w:wBefore` and
`w:wAfter` offsets, the public authoring surface, autofit column widths, and
bidirectional visual column order. It also owns applying a conditional region's
`w:trPr` at layout, which F-267 modeled and round-tripped without applying, and
with it the remaining DOCX-034 layout and render columns.
**Depends on**: F-267.
**Test gate**: golden.
`fixed_autofit_and_nested_table_geometry_matches_reviewed_word_pages` pins the
page count, per-row origins, and column widths for a fixed-grid, an autofit,
and a nested table in deterministic font mode.
**Delivered**: `CT_TblPr` gains `w:tblpPr` as a typed `CT_TblPPr`, plus
`w:tblOverlap`, `w:bidiVisual`, `w:tblCellSpacing`, `w:tblCaption`, and
`w:tblDescription`, and `CT_TrPr` gains `w:wBefore`, `w:wAfter`, a row
`w:tblCellSpacing`, and `w:hidden`, all at their existing schema slots. The
three new enums are `ST_TblAnchor`, `ST_YAlign`, and `ST_TblOverlap`, and
`w:tblpXSpec` reuses `AnchorAlignH`. The facade gains ten checked setters and
their readers, and `has_unmodeled_properties` narrows by exactly those names.
Layout gains `TableBlock::bidi_visual`, `TableRow::offset_left`, and
`autofit_column_widths`, which engages only for an autofit or absent layout
mode with an auto or absent width. `w:gridBefore`, `w:gridAfter`, `w:wBefore`,
`w:wAfter`, and `w:tblCellSpacing` now change geometry, and a conditional
region's `w:trPr` resolves into row height, header repetition, and row grid
offsets, which closes the DOCX-034 layout and render columns. Floating
placement stays with F-268b, so `w:tblpPr` round-trips and a floating table
still renders in the flow.

### F-268b, Floating table placement and wrap (M)
Floating table lowering, `place_floating_table`, the wrap and `ResolvedWraps`
integration, and float against float resolution within one page.
**Depends on**: F-268a.
**Test gate**: golden.
`floating_tables_match_reviewed_word_page_geometry_and_pagination` pins the
float origins, page count, and the wrapped line boxes beside a margin-anchored,
a page-anchored, and a text-anchored float.
**Delivered**: `TableBlock` gains `floating`, a boxed `FloatingTable` lowered
from the `CT_TblPPr` F-268a modeled onto the drawing anchor frames, so
`resolve_anchor_h` and `resolve_anchor_v` take it unchanged. The paginator's
table arm branches on it, and `Pager::place_floating_table` resolves the rect,
renders every row at that origin, records the body fragments, pushes one square
`PlacedWrap` carrying the four from-text distances, and never advances
`cursor_y`. `has_paragraph_relative_wrap` and `lookahead_wraps` now see a
floating table, so the text above a float is pushed aside and a `text`-anchored
float settles across the existing two passes. `document_has_wrapping_drawing`
sees one too, which is what routes a float document onto the two-pass path
rather than the single-pass restart path. A float that does not fit moves whole
to the next page, never splits, and never repeats a header row, and
`w:tblOverlap` resolves float against float within one page. The reciprocal
half, a non-floating table narrowing beside a float, and `w:cantSplit` row
splitting stay named follow-ups. No sample floats, so all 49 hash entries and
the seven-entry golden pixel manifest are unchanged.

### F-269, Complete section page semantics (L)
Add page borders, line numbering, variable-width columns, separators, vertical
page alignment, mirrored margins, book-fold settings, paper source, and section
footnote and endnote configuration.
**Depends on**: F-250, F-251.
**Test gate**: differential. Every supported section property survives
round-trip and changes only its declared layout behavior.
**Delivered**: `CT_PageBorders`, `CT_LineNumber`, `CT_PaperSource` and the
shared `CT_NoteProperties` join `CT_SectPr` beside typed `w:vAlign` and
`w:textDirection`, so `w:footnotePr`, `w:endnotePr`, `w:paperSrc`,
`w:pgBorders`, `w:lnNumType`, `w:vAlign` and `w:textDirection` leave
`extra_xml` while the retained children keep their slots through a new
sub-slot. The central defect is closed: `Section::set_columns` wrote `w:cols`
that `sect_pr_to_geometry` never read, and column tracks now reach pagination
with a separator rule, while the single-column path bypasses the track
arithmetic so all 49 hash entries stay unchanged. Page borders, margin line
numbering excluded from the PDF reading order, vertical page alignment and
mirrored margins all render. `ST_VerticalJc` gains `Both` and
`#[non_exhaustive]`, which is a breaking change to `rdocx-oxml`. DOCX-036
has checked note policies and placement through F-274.

### F-269a, Word GUI confirmation for section page semantics (S)
Record the Word-authored oracle for columns, page borders, line numbering,
vertical alignment and mirrored margins. F-269 could not: Word GUI automation
is not available on the machine that produced it, so the capture path landed as
the `#[ignore]` test `capture_f269_word_section_evidence` instead.
**Depends on**: F-269.
**Test gate**: differential. The capture asserts the installed Word build
before it records anything, and the recorded set becomes a pinned oracle.

### F-269b, True vertical distribution for section `w:vAlign="both"` (S)
`both` preserves its source value, lays out as `top` and emits one diagnostic
per section. Distributing the body band's paragraphs across the unused vertical
measure is the remaining work.
**Depends on**: F-269.
**Test gate**: integration. A `both` section distributes its blocks and emits
no diagnostic, while `top`, `center` and `bottom` are unchanged.

### F-269c, Column balancing and per-track line breaking (M)
Two gaps left open deliberately by F-269. Word balances column heights at a
continuous section break, and this workspace fills tracks left to right without
balancing. Word also breaks each track to its own measure, and this workspace
breaks a whole section to the first track's measure, which only differs when
`w:equalWidth` is `0` with tracks of different widths.
**Depends on**: F-269.
**Test gate**: differential. A balanced continuous break and an unequal track
list both match the pinned LibreOffice render.

### F-270, Complete settings and web settings authoring (L)
Model and author the remaining modern document settings, compatibility options,
proof state, update policy, default tabs, theme language, mail-merge settings,
and web settings with typed removal and diagnostics.
**Depends on**: F-244.
**Test gate**: round-trip. A public-authored settings package reports no
unmodeled supported children and preserves unknown extensions byte for byte.
**Delivered**: `SUPPORTED_SETTINGS` closes the thirty-one top-level names over
one `SETTINGS_ORDER` table, `CompatibilityOption` covers the complete closed
`CT_Compat` on-off set, `MailMerge` authors thirteen members at their own schema
positions, `SettingsDiagnostic` separates duplicated from malformed occurrences,
and `crates/rdocx-oxml/src/web_settings.rs` owns `w:webSettings` with a
read-only `div_ids` projection. `w:defaultTabStop` now reaches
`oxml-layout::LineBreakParams::default_tab_interval_pt`. DOCX-007 and DOCX-037
are `complete`.

### F-271, Uniform rich header and footer editing (L)
Complete all valid header and footer content, fields, controls, annotations,
drawings, tables, links, and inherited variant operations through the common
story API.
**Depends on**: F-252 through F-255.
**Test gate**: integration. The same rich subtree, including authored comment
anchors, can be authored in every header and footer variant and reopens with
correct part-scoped relationships.

### F-272, Rich footnote authoring (L)
The native facade creates normal footnotes with body references, resolves their
story IDs, reorders their exact part elements, and removes them with all body
references in one staged mutation. Common story operations edit rich
paragraphs, tables, fields, links, drawings, comments, and content controls.
Internal note IDs stay stable while visible labels follow body reference order.
**Depends on**: F-253 through F-255.
**Test gate**: differential. Rich notes and their references match Word in
numbering, page placement, continuation, and round-trip structure.

### F-273, Rich endnote authoring (L)
Create, edit, reorder, and remove endnotes with the same content and relationship
surface as footnotes while retaining an independent identifier namespace.
The native facade stages each mutation and reopens the package before
publication. Common story editing preserves exact untouched XML, separator
records, and endnote-owned picture and hyperlink relationships. Body references
across sections number independently from footnotes, and the endnote stream
flows from the section or document boundary under the selected placement policy.
**Depends on**: F-272.
**Test gate**: differential. Word confirms independent occurrence order across
sections and the selected policy places formatted labels and endnote bodies.

### F-274, Note separators, markers, and restart policy (L)
Checked document and section policies select number format, start, restart,
and placement for both note families. Special-record mutation authors the
separator, continuation separator, and continuation notice in each
relationship-resolved note part while preserving unrelated XML. Body and note
markers share one formatted label stream, and custom marks leave numeric
numbering untouched. Footnotes reserve their page area. Endnotes flow from
their section or document boundary and carry to later pages. The pinned Word
build ignores `beneathText` even with a section override, while native layout
places the footnote beneath body text.
**Depends on**: F-269, F-272, F-273.
**Test gate**: differential. The pinned Word fixtures confirm document and
section end placement, section and page restart, custom marks, separators,
and carried-note notices. A native deterministic test records the pinned
`beneathText` divergence. Round-trip and atomic tests cover source XML and
invalid mutations without disturbing unrelated section numbering.

### F-275, Cross-story bookmarks, ranges, and annotations (L)
Create and mutate bookmark pairs, comment endpoints, permission ranges and
spelling or grammar proofing ranges in every valid story and nested block
control. The native inventory uses immutable story-qualified endpoints.
Comment pair removal retains the reference and definition as a point comment,
while moving the pair moves its reference run. Modern metadata, permission
policy and revision move ranges have separate owners.
**Depends on**: F-253, F-254.
**Test gate**: round-trip. Nested and crossing-invalid ranges are respectively
preserved or rejected atomically, and valid ranges retain exact endpoints.

### F-276, Complete fragment conflict and dependency policy (L)
Cross-document block fragment import supports every story owner and nested
block-control paragraph boundary. It closes style aliases and links, numbering
overrides, custom XML bindings and item properties, notes, comment threads,
paired markers, revisions, charts, diagrams, embeddings and reachable opaque
package extensions. External edges are retained without fetching. Compatible
imports publish one reopened candidate, with deterministic identity maps and
atomic integrity failures. Preserved opaque companions gain no new decoding
or rendering support.
**Depends on**: F-256, F-270 through F-275.
**Test gate**: regression. Importing a full-story fragment into a conflicting
destination remaps every dependency deterministically and leaves no dangling ID.

### F-277, Glossary and building-block creation (L)
Create, classify, update, insert, and remove glossary documents, AutoText,
building blocks, placeholders, and their related content through public APIs.
**Depends on**: F-237, F-253, F-276.
**Test gate**: round-trip. Public-created entries retain category, behavior,
content, relationships, and unsupported siblings after insertion and reopen.
Typed creation requires dependency-free content. Fragment-backed creation and
insertion share the complete dependency transaction. Last removal retains
one valid empty glossary part. Binding a placeholder updates an existing
control without changing its discriminator. Stale snapshots and duplicate
authored names fail atomically.

### F-278, General simple and complex field builder (L)
Provide typed and raw-instruction-safe builders for simple and complex fields,
nested instructions, ordered begin-separate-end runs, locks, dirty state,
format switches, and cached display content.
**Depends on**: F-260.
**Test gate**: round-trip. Every supported field shape reopens with identical
instruction semantics and ordered cached content.

### F-279, Pagination field materialization across stories (L)
Materialize PAGE, NUMPAGES, SECTION, SECTIONPAGES, PAGEREF, and related layout
fields in every supported story using one deterministic layout snapshot.
**Depends on**: F-263, F-271 through F-274, F-278.
**Test gate**: differential. Body, header, footer, note, and text-box field caches
match the pinned Word page and section values.

### F-280, Captions, sequences, and complete cross-references (M)
Author captions and labels, sequence fields, bookmark targets, and complete REF
number, position, hyperlink, and context switches.
**Depends on**: F-248, F-275, F-278.
**Test gate**: differential. Figure, table, equation, and numbered-heading
references match Word before and after insertion and renumbering.

### F-281, Indexes and tables of figures and authorities (L)
Author source markers and rebuild INDEX, TOF, and TOA result structures with
cached entries, page ranges, leaders, links, and preserved formatting.
**Depends on**: F-278 through F-280.
**Test gate**: differential. Mutating sources produces the same ordered entries
and page targets as the pinned Word update.

### F-282, Citations and bibliography authoring (L)
Create the native bibliography source and field-authoring foundation and the
measured citation and bibliography formatter subset, preserving producer
metadata, locale data and unavailable result caches with diagnostics. The user
moved the remaining full Word catalogue work to F-X192 in S91 before S90
publication. Document exact admitted inputs and verified output coverage,
including the 210-of-223 dense APA development checkpoint, without claiming
full catalogue parity. New formatting expansion belongs to F-X192.
**Depends on**: F-278.
**Test gate**: differential. Public source-built admitted citation and
bibliography controls match pinned Word identifiers, ordering, rich display
and package round trips. Outside the measured materialization boundary,
inspection and authoring retain source data. Unfinished recognized standard
branches fail the whole update atomically with an explicit error. Noncatalogue
branches retain caches with report diagnostics. Atomicity and XML preservation
gates remain mandatory.

### F-283, Complete numbering-aware navigation fields (L)
Schedule this unfinished story in S95.2. Close all numbering interactions across
TOC, STYLEREF, REF, PAGEREF, captions,
and document outline results, including table-cell headings and suppressed
paragraphs.
The native numbered outline retains accepted physical body, cell and nested
control owners using production cascade and numbering facts. Numbered STYLEREF
and relative REF share those facts and actual placement. Generated caches do
not supply source headings or copied sequence events. Explicit cache publication
retains its transaction and final-pagination boundaries. Native lifecycle
qualification remains part of the integrated gate, with unavailable historical
captures requiring fresh observation.
**Depends on**: F-248, F-279 through F-282, F-X200.
**Test gate**: regression. One multilevel numbered document stays consistent
across visible markers, navigation structures, references, and saved caches.

### F-284, Stable container-wide template grammar (L)
Define the public template grammar, formatting hooks, filters, nested paths,
whitespace behavior, errors, and structural expansion across every supported
story and container.
**Depends on**: F-253, F-261, F-276.
**Test gate**: regression. The versioned grammar renders the same payload across
body, table, header, footer, note, and text-box locations without run-split loss.

### F-285, Content control creation and lifecycle (L)
Create, inspect, edit, move, clone, and remove block, row, cell, paragraph, and
inline content controls with typed identity, alias, tag, lock, appearance, and
placeholder behavior. Public creation admits rich text and plain text. Other
kinds name F-286 and publish nothing. Python exposes insert, metadata, remove,
and unwrap on the frozen snapshot. Move and clone stay on the Rust facade.
WASM and CLI gain no method.
**Depends on**: F-253, F-254.
**Test gate**: round-trip. Each control location and property survives public
creation and mutation with no raw-XML fallback.

### F-286, Rich, repeating, and typed content controls (L)
Author rich text, plain text, date, checkbox, picture, combo, drop-down, group,
repeating-section, and repeating-item controls with type-specific validation.
`set_content_control_type` writes the payload onto an F-285 shell.
`repeat_content_control` clones the first repeating item. The last repeating
item stays through `remove_content_control`. Citation, equation, bibliography,
and document-part kinds stay refused.
**Depends on**: F-285.
**Test gate**: differential. Every supported control passes the pinned native
Word comparison under replacement and documented equivalent repetition.
Q24 retains clone-first append and last-item refusal as explicit intentional
differences from Word's addressed-item default and whole-section deletion.
Authentic Word provenance, version and input identity are mandatory. Locally
constructed expectations do not certify Word.

### F-287, Custom XML stores and data binding authoring (L)
`add_custom_xml_store` creates one custom XML item and its properties part
through the bibliography relationship sequence and returns the braced item id.
Schema URIs are stored in caller order and are not fetched.
`set_content_control_binding` writes the three `CT_DataBinding` strings onto an
existing shell. Value updates stay on the existing tag and bind setters.
Unknown item bytes stay byte-identical. Bibliography keeps its own item bytes.
**Depends on**: F-285.
**Test gate**: round-trip. Bound controls resolve, update, and reopen against the
correct store while unknown store content remains byte-identical.

### F-288, Legacy form field creation (M)
Create text, checkbox, and drop-down legacy fields with complete supported help,
status, default, formatting, size, list, and calculation properties.
**Depends on**: F-237, F-278.
**Test gate**: differential. Public-created legacy fields match Word and retain
their typed values through update and reopen.
Explicit reset defaults use `Field::legacy_form_default_value` and the batch
`Document::legacy_form_fields_with_defaults` query. The public
`LegacyFormFieldData` and `LegacyFormFieldInfo` structs keep their existing
fields. Python exposes the readonly `default_value` property. Implemented
queries and native evidence remain separate from final sprint acceptance.

### F-289, Modern Word form authoring (L)
Compose content controls, protection, editable ranges, validation, placeholders,
and repeating data into a high-level modern form surface without creating a
second document model.
**Depends on**: F-275, F-285 through F-288.
**Test gate**: differential. A dense source-built form behaves and renders like
the pinned Word form across fill, reset, protect, and reopen operations.

### F-290, Mail-merge package and data-source authoring (M)
Author mail-merge settings, field mappings, recipients, connection metadata,
and an offline embedded table. External retrieval stays policy-controlled and
offline by default. New mappings use the 30 Word canonical role ids in
MS-OI29500 2.1.369 order. Word reads field-map data by position and ignores
mapped names. A mapped slot uses type dbColumn. An unused slot uses type null.
Query returns logical mappings in that role order and omits null padding.
The story does not execute connectors or arbitrary MERGEFIELD aliases.
`mail_merge_package` is absent only when no recognized owned configuration
remains. Opaque residual XML is not a configuration. A package has at most
one recipient-data part. The source relationship type is `mailMergeSource`
for both data source and ODSO source, and header ownership follows the
qualified XML reference. The implemented package API stores and reads this
metadata without executing a connector. Final integrated acceptance remains
required.
**Depends on**: F-233, F-270, F-278.
**Test gate**: round-trip. A public-created merge package retains its declared
source and mappings, and unavailable external data returns diagnostics.

### F-291, Tracked insertion and deletion authoring (L)
Create tracked text, paragraph, table, row, cell, and nested-story insertions
and deletions with deterministic revision IDs, authors, dates, and accepted and
original views.
**Depends on**: F-253, F-254.
**Test gate**: differential. Authored revisions match Word structure and both
views across save, reopen, accept, and reject.

### F-292, Property revisions and move ranges (L)
Author paragraph, run, table, row, cell, numbering, and section property changes
plus paired move-from and move-to ranges in every valid story.
**Depends on**: F-275, F-291.
**Test gate**: differential. Property and move revisions match the pinned Word
result and resolve atomically in both directions.

### F-293, Complete comments and modern comment metadata (L)
Create comments, replies, people identities, resolved state, anchors, and modern
comment extension metadata across body, tables, notes, headers, footers, and
text boxes.
**Depends on**: F-275, F-291.
**Test gate**: round-trip. Every comment thread retains its range, identity,
reply graph, and resolved state after unrelated story edits.

### F-294, Permission ranges and protection integration (M)
Author editable ranges for users and groups, validate paired markers, and
compose them with document protection and supported form-filling policies.
**Depends on**: F-275, F-289.
**Test gate**: differential. Protected documents expose only the declared
editable ranges and reopen without repair.

### F-295, Comparison output as complete revisions (L)
Make comparison emit the complete tracked-revision surface, including property
changes, moves, tables, controls, fields, notes, drawings, and related stories.
**Depends on**: F-234, F-235, F-291 through F-293.
**Test gate**: differential. Pinned document pairs produce the same revision
semantics and accepted and original views as Word.

### F-296, Collaboration identity and deterministic time policy (M)
Provide one caller-controlled identity and clock policy for comments, revisions,
properties, signatures, fields, and generated package metadata. Deterministic
mode never reads ambient user or wall-clock state.
**Depends on**: F-244, F-249, F-291, F-293.
**Test gate**: regression. Identical explicit identity and time input produces
byte-identical collaboration packages across repeated runs.

### F-297, Complete Word drawing anchor and effect authoring (L)
Author inline and anchored pictures with page, margin, column, paragraph, and
character-relative positioning, wrap modes, distances, overlap, crop, rotation,
transform, fill, line, and supported effects.
**Depends on**: F-255, F-262.
**Test gate**: golden. A source-built drawing matrix matches the pinned Word
geometry and deterministic raster output.

### F-298, Shapes, text boxes, groups, and connectors in Word (L)
Expose shared DrawingML shapes, connectors, groups, and rich text boxes through
WordprocessingDrawing without requiring PresentationML or raw XML APIs.
**Depends on**: F-253, F-297.
**Test gate**: differential. Public-created Word shapes reopen with the same
geometry, text story, relationships, and rendering as the pinned reference.

### F-299, AlternateContent, VML, and SVG compatibility authoring (L)
Generate modeled modern choices and bounded transitional fallbacks for shapes,
text boxes, watermarks, SVG images, and legacy consumers. Callers select a
compatibility policy rather than supplying raw wrappers.
**Depends on**: F-298.
**Test gate**: round-trip. Each choice and fallback pair is schema ordered,
relationship complete, and accepted by the pinned modern and compatibility
oracles.

### F-300, Charts at arbitrary Word insertion points (M)
Insert and edit charts in body, cells, headers, footers, notes, and text boxes
where WordprocessingML permits them, with part-scoped embedded workbooks and
deterministic relationships.
**Depends on**: F-158, F-255, F-253.
**Test gate**: differential. Equivalent charts at every valid insertion point
match Word package ownership and rendering.

### F-301, SmartArt and diagram authoring in Word (L)
Create and edit Word SmartArt and diagram parts through the shared typed model,
including data, layout, colors, styles, relationships, and deterministic
fallback rendering.
**Depends on**: F-219, F-220, F-255.
**Test gate**: differential. A source-built Word diagram reopens, renders, and
retains unsupported extension data like the pinned Word reference.

### F-302, Embedded objects, icons, and alternative-format parts (M)
Attach, replace, extract, and remove embedded packages, object icons, linked
objects, and bounded alternative-format import parts without executing their
payloads.
**Depends on**: F-236, F-255.
**Test gate**: round-trip. Each safe object retains exact bytes and ownership,
and removal leaves no orphan relationship or content-type override.

### F-303, Drawing and embedded-content layout completion (L)
Lay out and render the supported drawings, text boxes, charts, diagrams, object
icons, and compatibility choices in every valid Word story with source
provenance and accessibility metadata.
**Depends on**: F-297 through F-302.
**Test gate**: golden. The combined drawing page matches the pinned Word oracle
at the declared geometry and SSIM thresholds.

### F-304, Typed package extensibility facade (L)
Create, inspect, replace, and remove arbitrary safe custom parts through typed
content types, owner-scoped relationships, explicit external-target policy, and
validated package publication.
**Depends on**: F-243, F-249, F-255.
**Test gate**: round-trip. A source-built extension graph remains reachable,
deterministic, and lossless while unsafe paths and relationship cycles fail.

### F-305, Attached templates, web extensions, and task panes (L)
Author and inspect attached-template relationships, web settings, web-extension
stores, task panes, content-add-in declarations, permissions, and external
resource locations without executing web content.
**Depends on**: F-270, F-304.
**Test gate**: round-trip. Every public-created declaration reopens with exact
ownership and reports unavailable execution explicitly.

### F-306, Executable compatibility attachment and signature rules (M)
Attach and remove caller-supplied VBA, ActiveX, OLE, and custom UI payloads as
opaque bytes, and define package and VBA signature retention, invalidation, and
re-signing requirements for every mutation.
**Depends on**: F-172, F-236, F-238, F-304.
**Test gate**: regression. Mutation policy never presents an invalid signature
as valid, never executes a payload, and preserves unrelated bytes exactly.

### F-307, Complete accessibility authoring and audit (L)
Author alternative text, decorative flags, table headers and scopes, reading
order, languages, accessible links, equations, controls, drawings, and document
metadata, then align DOCX audit results with tagged PDF semantics.
**Depends on**: F-266 through F-303.
**Test gate**: differential. A source-built accessible document passes the
declared Word and tagged-PDF structural checks with no false clean result.

### F-308, Fully modeled and losslessness diagnostics (L)
Report every modeled, preservation-only, unsupported, unsafe, orphaned, or
lossy feature by stable document and package path. A public-authored document
can assert that it contains no unexplained raw XML or unsupported semantics.
**Depends on**: F-264 through F-307.
**Test gate**: regression. Deliberate unsupported content produces one stable
diagnostic, while the complete source-built document reports fully modeled.

### F-309, Strict, transitional, and repair-free conformance (L)
Validate package relationships, content types, expanded names, schema child
order, required attributes, Strict and Transitional vocabulary, and supported
markup compatibility before publication.
**Depends on**: F-X077, F-308.
**Test gate**: differential. The complete generated corpus passes the strict
validator and pinned Word no-repair check, and one mutation per rule fails.

### F-311, Positioned paragraph frame placement (M)
Lay out and render the `w:framePr` positioned paragraph frame, including its
anchors, wrap mode, drop cap and the text that flows around it. F-264 models
and authors the whole property, so this story is layout and rendering only.
**Depends on**: F-264.
**Test gate**: golden. A page holding a margin-anchored frame, a page-anchored
frame and a drop cap matches the pinned deterministic geometry, and the
surrounding text wraps where Word wraps it.

### F-312, Run visual effect render projection (L)
Render the run effects F-265 models but does not paint: `w:outline` stroke-only
glyphs, `w:shadow` and `w:emboss` and `w:imprint` relief, the `w:bdr` character
border box, `w:kern` gating by size, and `w:fitText` horizontal segment
scaling. Needs new segment state in `oxml-layout` and the matching PDF backend
work, which is why F-265 stopped at the model.
**Depends on**: F-265.
**Test gate**: golden. One deterministic page carrying every effect matches its
pinned geometry, and a run with no effect is byte identical to the same run
before this story.

### F-310, Determinism, resource limits, bindings, and stability gate (L)
Close M24 with byte determinism, explicit memory and time bounds, cancellation,
complex-document performance budgets, native, Python, WASM, and CLI capability
classification, stable template grammar, final README refresh, and a separate
1.0 readiness decision.
**Depends on**: F-264 through F-309.
**Test gate**: regression. The complete milestone matrix has no unexplained
partial row, all required public surfaces pass their gates, and repeated output
is byte-identical under the declared deterministic inputs.

---

## Cross-cutting

### F-X001, rdocx-cli tests (M)
The published binary has one compiled-executable integration test for each of
its seven subcommands in a single test binary. Fixtures are constructed in
code. Text extraction preserves document order, and both render branches use
bundled-font deterministic output.
**Test gate**: all seven named command integration tests pass, and the text,
validation, and deterministic-render sensitivity mutations fail.

### F-X002, README example correctness (S)
The three root README Rust examples use `rust,no_run` and compile against the
current `rdocx` rlib without executing filesystem writes. They cover blank
authoring, read and mutation, and render and export through public facade APIs.
**Test gate**: `python3 scripts/readme_doctests.py` compiles all three examples.

### F-X003, Deduplicate the sample generators (S)
`generate_all_samples.rs` and `generate_samples.rs` overlap substantially.
**Test gate**: one generator produces every sample the harness needs.

### F-X004, Fix the shared temp path in the test suite (S)
`integration_test.rs` writes to a fixed, non-unique temp path shared across
concurrent runs.
**Test gate**: two concurrent `cargo test` runs both pass.

### F-X005, Tag rpptx-v0.1.2 (S)
Retain complete registry metadata after the immutable partial 0.1.0
publication, remove the CI-only tool dependency exposed by the 0.1.1 workflow,
prepare the exact incubating family at 0.1.2, and publish it through a newly
reviewed release tag before released rdocx consumers cut over.
**Depends on**: F-047 through F-050.
**Test gate**: all 12 incubating packages resolve from crates.io at 0.1.2 with
the expected owner, and the GitHub release targets the newly reviewed sprint
SHA.

### F-X006, Tag the expanded rpptx family (S)
Prepare the complete 14-package incubating family at 0.1.3, including
`oxml-cli-support` and `rpptx-cli`, then publish it only through
`/release rpptx-v0.1.3` after the command's separate final approval. The
complete family is published at 0.1.3. The immutable `rpptx-v0.1.2` tag and
its 12 published packages remain unchanged.
**Depends on**: F-143, F-144, F-145.
**Test gate**: all 14 incubating packages resolve from crates.io at 0.1.3 with
the expected owner, and the GitHub release targets the reviewed sprint SHA.

### F-X007, Integrate PR 25 and stable crate documentation (L)
Integrate Jon Stokes's PR 25 through the sprint branch, retaining contributor
credit in the GitHub merge record. The public Word facade gains custom list
definitions, per-paragraph numbering, composable hard line breaks and
hyperlinks, and fixed table-column widths. Rejected list updates remain
side-effect free, and fixed table geometry keeps the table width, grid, and
spanning cell widths consistent. Every stable crate has a package README that
states when to use it, links to its API documentation, and includes a current
example or a clear deprecation path. The README examples are compile-checked.
Typed numbering edits preserve unsupported attributes and child XML in schema
order across namespace aliases and collisions. Repeated tab stops carry public
source-occurrence provenance so edits, insertions, removals, and explicit
clears retain producer ownership in deterministic linear work. The public tab
parser tracks namespace scopes and accepts both empty and expanded tab-stop
elements. Preservation carriers extend one expanded-name `mc:Ignorable`
attribute without duplicating it, using the actual property ancestor scope
rather than a document-wide declaration list. Style, body, table-cell, header,
footer, footnote, and endnote paragraph properties retain established aliased
and default WordprocessingML parsing. Nested tab namespace scope has a normal
64-element depth bound. These public model additions set the stable release
boundary at 0.5.0.
**Test gate**: the merged PR's focused round-trip suite passes against current
`main`, the two rejected-state and table-geometry regressions pass, and every
stable crate README example compiles against its packaged crate. Numbering
round trips cover schema order, foreign namespace collisions, nested property
markup, provenance-only replacement, repeated occurrence ownership, explicit
clear carriers, namespace shadows, and expanded tab elements. The hash harness
remains 28 of 28. The gate also covers direct style and paragraph boundaries,
table cells, headers, notes, foreign same-local negatives, property-local
compatibility scope, and bounded deep tab aliases. Stable package archives stay
below 10 MiB, and the public migration examples compile.

### F-X008, Tag v0.5.0 (S)
The stable workspace package, nine internal pins, and eleven inherited
lockfile packages are 0.5.0 after F-X007. The exact seven stable crates.io
packages are published at 0.5.0 from the reviewed `v0.5.0` tag. The two Python
project versions and `rdocx-wasm` inherit 0.5.0 without gaining publication
authority. All 15 incubating manifests remain at 0.1.3, with exactly 14 in the
incubating crates.io family and `rpptx-wasm` unpublished. `publish.yml` runs the
exact stable and incubating metadata preflights before its patched 21-package
workspace dry run. No incubating, WASM, Python, or npm package is part of the
stable publication.
**Depends on**: F-X007.
**Test gate**: the stable metadata regression proves the workspace version,
nine pins, eleven lock entries, two Python versions, WASM literals, README
requirements, exact stable publication set, and unchanged incubating 0.1.3
state. The workflow contract, 12 README examples, 28-entry hash harness, exact
patched 21-package dry run, seven stable archive inventories, and `cargo deny`
pass. All seven stable packages resolve independently from crates.io at 0.5.0
under owner `mantissaman`, the GitHub release targets the reviewed sprint SHA,
and the PR 25 contributor credit and merge note remain visible on GitHub.

### F-X009, README coverage for every workspace crate (L)
Every one of the 26 Cargo workspace packages declares a README. Each document
states what the crate owns, when it should be used directly, its relationship
to adjacent packages, and provides a concrete Rust, CLI, Python, or JavaScript
example appropriate to that package. Internal and unpublished packages are
labelled honestly and gain no publication authority. The README runner checks
the exact workspace package set, required sections, manifest wiring, examples,
and archive inventory.
**Test gate**: `python3 scripts/readme_doctests.py` verifies exact README
coverage for all 26 workspace packages, compiles 26 Rust examples, validates
the CLI, Python, and JavaScript snippets, and proves all 21
publishable archives contain the byte-identical declared README.

### F-X010, Tag v0.6.0 (S)
Prepare the complete stable train at the next minor version, 0.6.0. The eleven
workspace-version packages move together, including the exact seven crates.io
packages and the four unpublished Python and WASM support packages. Stable
README dependency examples, metadata regressions, lock entries, Python project
versions, and WASM contract literals move to 0.6.0. The incubating train remains
at 0.1.3. The reviewed `/release v0.6.0` workflow publishes only the exact
seven stable crates after full verification, a clean microscope, a clean
sprint review, and separate immediate approval. No PyPI, npm, WASM, Python, or
incubating publication is authorized.
**Depends on**: F-X009.
**Test gate**: the stable release regression proves the eleven-package train,
nine internal pins, exact seven-package publication set, README requirements,
lock entries, Python project versions, WASM literals, and unchanged incubating
train. The exact 21-package dry run, README compilation and archive inventory,
28-entry hash harness, and supply-chain gate pass. All seven crates resolve at
0.6.0 under owner `mantissaman`, each crates.io README is present, and the
annotated `v0.6.0` tag targets the reviewed sprint SHA.

### F-X011, Tag rpptx-v0.2.0 (S)
The complete incubating train is published at the next minor version, 0.2.0. The
fourteen publishable `oxml-*` and `rpptx-*` packages move together with
unpublished `rpptx-wasm`, their root dependency pins, lock entries, README
dependency examples, source assertions, workflow regressions, and local WASM
package version. The completed stable train remains at 0.6.0. Incubating 0.2.0
was published only after full verification, a clean sprint review, and
separate immediate approval. `/release rpptx-v0.2.0` published only the exact
fourteen incubating crates. No npm, PyPI, Python, WASM, or stable package was
published.
**Depends on**: F-X010.
**Test gate**: the incubating release regression proves the fifteen-package
preparation group, fourteen internal pins, exact fourteen-package publication
set, README requirements, lock entries, source and workflow assertions, and
unchanged stable train. The exact 21-package dry run, README compilation and
archive inventory, 28-entry hash harness, WASM package gate, and supply-chain
gate pass. All fourteen crates resolve at 0.2.0 under owner `mantissaman`, each
crates.io README is present, and the annotated tag targets the reviewed sprint
SHA used by the successful GitHub release workflow.

### F-X012, Restore pinned CI toolchains (M)
Hosted CI installs the reviewed Poppler 26.01.0 rendering oracle from its exact
source archive and SHA-256 rather than a moving package-manager version. The
shared installer bounds download and streaming extraction resources, rejects
unsafe archive members and populated prefixes, builds only the three required
tools, and verifies each runtime identity. Test, MSRV, both Python binding rows,
and Presentation fidelity invoke it unconditionally before use. The WASM job
verifies the official Binaryen 125 Linux archive and exact
`wasm-opt version 125 (version_125)` release identity. Product code, package
versions, published artifacts, and rendering baselines remain unchanged.
Test and MSRV also install exact uv 0.10.2 through the reviewed official setup
action, isolate its cache, and run their corpus tests with an explicit 8 MiB
Rust test-thread stack.
They run on Ubuntu 24.04 and install LibreOffice 26.2.5.2 from the reviewed official Linux x86-64
archive before the full workspace suite. The shared installer verifies SHA-256
`2f03bfb2ac9f33ea7c77331b4b7a23300fb0ed7443566046bf8b5bc51c1bed1e`,
uses bounded streaming extraction, refuses populated prefixes, and checks the
exact reviewed build identity before the three `rpptx-chart` viewer gates run.
The installer also declares the exact Ubuntu runtime-library package set needed
to execute that official build.
**Test gate**: behavioral regressions execute every source, resource, runtime,
and prefix guard. Workflow mutations reject missing, conditional,
failure-tolerant, or successfully short-circuited installer steps and reject a
weakened Binaryen checksum or identity gate. They also reject uv action,
version, cache, or stack drift. The same contract rejects LibreOffice version,
checksum, bound, runtime, ordering, or consumer-step drift. Full verification
and a hosted pull-request CI run at the reviewed SHA pass with all 28 hashes
unchanged.

### F-X013, Footnote and endnote placement (M, split at design)
Carries the footnote half of the external PR 2 contribution, whose
anchored-drawing half was superseded by F-X007 and the M7 anchor work. Split
into three children at design time, when fixing endnote placement and splitting
oversized notes were both taken into scope. The parent closes when every child
closes.

### F-X013a, Footnote line advance (S)
Footnote text advances horizontally across the segments of a line rather than
drawing every segment at the same indent. A footnote assembled from several
runs, which is what any footnote carrying mixed formatting produces, no longer
collapses into an unreadable stack at a single x. The advance accumulates the
segment width that line breaking already computed, so the fix introduces no new
measurement.
**Test gate**: regression, named as a sentence describing the failure it
prevents. A footnote built from several differently formatted runs renders its
segments at strictly increasing x, and a single-segment footnote is unmoved. The
hash harness carries an expected delta for every baseline holding a
multi-segment footnote, stated and justified in the commit.

### F-X013b, Footnote reservation and splitting (L)
Pagination reserves the height a page's notes occupy before body content fills
the text area, so body text and the note area no longer overlap. A page reserves
the separator offset once and each distinct note referenced by a line placed on
that page once, which keeps a note with the page carrying its reference rather
than with the paragraph that owns it. A note too tall for the space remaining
splits at a line boundary and continues on the next page, so an oversized note
can neither starve a page of body content nor stall pagination. Notes are laid
out once into a shared height map that the reservation and the rendering pass
both consume, so a reserved height and its rendered height cannot diverge.
**Depends on**: F-X013a.
**Test gate**: regression, named as sentences describing the failures they
prevent. A page whose body fills the text area leaves the reserved note area
clear. A note taller than its remaining space continues on the following page
without repeating its marker. A page carrying two references to one note
reserves that note once. The hash harness carries an expected delta for every
baseline holding a note, stated and justified in the commit.

### F-X013c, Endnotes at the document end (M)
Endnote references stop rendering their note at the foot of the page that
carries the reference. Endnotes collect into a document-end sequence rendered
after the final body page in reference order, while footnotes keep their
per-page placement. The layout carries the two note streams distinctly rather
than a single identifier that a footnote and an endnote of the same number both
match, which today resolves to whichever the footnote part happens to define.
**Depends on**: F-X013b.
**Test gate**: regression, named as sentences describing the failures they
prevent. A document mixing footnotes and endnotes places each stream in its own
region. A footnote and an endnote sharing a number resolve to their own note
rather than both to the footnote. The hash harness carries an expected delta for
every baseline holding an endnote, stated and justified in the commit.

### F-X017, Notes broken to their own section's width (S)
A note is line-broken to the width of the section that references it rather
than to the final section's width. `NoteRegistry` is built once ahead of
pagination against one content width, which is correct for every document whose
sections share a page size and wrong for any that does not. Note positioning is
already per-section, so this closes the half F-X013b left open.
**Depends on**: F-X013b.
**Test gate**: regression. A document whose two sections differ in page width
breaks each note to the measure of the section holding its reference, and a
single-section document is byte-identical to before.

### F-X014, Kashida justification values (S)
`ST_Jc` accepts `lowKashida`, `mediumKashida` and `highKashida`, mapping each to
justified alignment instead of rejecting the value.

The consequence is larger than the alignment. `CT_PPr::from_xml` propagates the
rejection with `?`, and that error travels all the way out of
`CT_Document::from_xml`, so a document carrying one of the three Arabic
justification settings **fails to open at all**. This is a load failure, not a
layout inaccuracy.
**Test gate**: regression, named as a sentence describing the failure it
prevents. A document whose paragraph carries each kashida value opens and lays
out justified, and the existing rejection still holds for a genuinely unknown
string. The hash harness is unchanged, since no recorded baseline carries a
kashida value.

### F-X024, Move the theme adapter into rdocx-oxml (M)
`oxml-drawing` hosts `impl From<&CT_OfficeStyleSheet> for
rdocx_oxml::theme::Theme`, which is the single documented exception to the rule
that nothing in `oxml-*` depends on `rdocx-*`. That one edge makes the two
publication trains mutually dependent: `rdocx-layout` depends on `oxml-layout`
and `oxml-drawing` depends on `rdocx-oxml`, so neither train can publish first
once both carry breaking changes.

The adapter moves to `rdocx-oxml`, which the orphan rule permits because `Theme`
is local there and `CT_OfficeStyleSheet` is the foreign type. The edge inverts
to stable depending on incubating, the architecture rule loses its exception and
becomes absolute, and train-at-a-time publication works in one fixed order
forever: incubating, then stable.

`rdocx-oxml` gains a dependency on `oxml-drawing`, so a Word-only consumer now
compiles DrawingML. That is the accepted cost, chosen over deleting an adapter
that exists so `rdocx-layout`'s `LayoutInput.theme` does not churn when
PresentationML themes reach Word layout.
**Depends on**: F-X020.
**Test gate**: regression. The conversion produces the same `Theme` from the
same `CT_OfficeStyleSheet` as before the move, `cargo tree` shows no `oxml-*`
package depending on any `rdocx-*` or `rpptx-*` package, and the workspace
still builds with all 28 hashes unchanged.

### F-X022, Tag rpptx-v0.3.0 (S)
The complete incubating train moves to the next minor version, 0.3.0, because
S41 broke its public API rather than merely extending it. `oxml-layout` renamed
`TextSegment::footnote_id` and `GlyphRun::footnote_id` to `note`, changing the
type from `Option<i32>` to `Option<NoteRef>`, and added two fields to
`LineBreakParams`. Under semver a 0.x minor bump is the correct response.

The fifteen packages carrying an explicit 0.2.0 move together, their root
dependency pins, lock entries, README dependency examples and the local
`rpptx-wasm` version with them. Exactly fourteen are published: `rpptx-wasm`
stays unpublished. The stable train stays at 0.6.0 during this story, and its
pins on the incubating crates move to 0.3.0 so the later stable release can
resolve against a published 0.3.0.

This story prepares and, through `/release rpptx-v0.3.0`, publishes. Publication
happens only after full verification, a clean microscope, a clean sprint review
and separate immediate approval at the reviewed SHA. No npm, PyPI, Python, WASM
or stable package is authorized.
**Depends on**: F-X020.
**Test gate**: the incubating release regression proves the fifteen-package
preparation group, the fourteen internal pins, the exact fourteen-package
publication set, README requirements, lock entries and the unpublished
`rpptx-wasm` literal. The patched workspace dry run, archive inventory under
10 MiB, README compilation and `cargo deny` pass, and all 28 hashes stay
unchanged.

### F-X023, Tag v0.7.0 (S)
The complete stable train moves to 0.7.0, because S41 broke its public API.
`rdocx-oxml` added `note_type` to `CT_Footnote`, six fields to `CT_Anchor` and
four variants to `WrapType`, each of which breaks an exhaustive match or a
struct literal. `rdocx-layout` added fields to `ParagraphBlock` and
`AnchoredDrawing`. The `rdocx` facade's own public API is unchanged, and it
moves with its train regardless.

The eleven workspace-version packages move together: the exact seven crates.io
packages plus the four unpublished Python and WASM support packages. README
dependency examples, metadata regressions, lock entries, the two Python project
versions and the WASM contract literals move to 0.7.0. The incubating train
remains at 0.3.0.

`/release v0.7.0` publishes only the exact seven stable crates, after full
verification, a clean microscope, a clean sprint review and separate immediate
approval. No PyPI, npm, WASM, Python or incubating publication is authorized.
**Depends on**: F-X022. The stable crates depend on `oxml-layout`, so the
incubating train has to be resolvable at 0.3.0 on crates.io before the stable
train that pins it can publish. This is the reverse of the S39 order, where only
one train moved.
**Test gate**: the stable release regression proves the eleven-package train,
the nine internal pins, the exact seven-package publication set, README
requirements, lock entries, Python project versions, WASM literals and the
unchanged incubating train at 0.3.0. The patched workspace dry run, archive
inventory, README compilation and `cargo deny` pass, and all 28 hashes stay
unchanged.

### F-X025, /verify must run the release regressions (S)
`/verify --full` runs formatting, lints, the workspace suite, the hash harness,
the prose rules, the no-default-features path, the WASM targets, docs, packaging
and the supply-chain check. It does not run
`python3 -m unittest scripts.test_sprint_workflow`, which holds the release
family preflights that `.github/workflows/publish.yml` invokes by name as the
publication gate.

S42 demonstrated the gap rather than theorised it. F-X022 moved every version
carrier under `crates/`, passed the entire local gate, and still left the
incubating preflight and the `ci.yml` WASM literal asserting the old version. It
would have failed in CI at publication time.
**Test gate**: regression. A deliberately stale version literal in
`scripts/test_sprint_workflow.py` or a workflow file fails `/verify --full`,
and a clean tree passes it.

### F-X026, CI must run the release regressions too (S)
`/verify` step 6 runs `python3 -m unittest scripts.test_sprint_workflow` after
F-X025, so the release family preflights no longer run for the first time on a
tag. `.github/workflows/ci.yml` does not. Its `prose` job runs the sprint's other
two standard-library checks, `prose_check.py` and `sync_agent_skills.py --check`,
and not this one, so a contributor who does not run `/verify` can move a version
carrier and see a green pull request.

Filed by the S43 sprint review, `.claude/reviews/S43-sprint-review-pass-1.md`,
finding N1. It is narrower than the defect S42 hit, since F-X022 was authored
through the local gate, which is why it was not fixed inside F-X025.
**Depends on**: F-X025.
**Test gate**: regression. The module runs in a named CI job, asserted the way
the other job contracts are, and a stale version literal fails that job.

### F-X027, Wire the golden-PNG gate into something (S)
`scripts/golden_png_harness.py` generates deterministic PDFs, rasterises page one
at 150 DPI with the pinned Poppler oracle, and compares decoded pixels against
`scripts/golden_pixel_manifest.json`. `docs/hld/12-testing-strategy.md` describes
it in full. It appears in no `/verify` step and no CI job, so it runs only when
somebody remembers it, and a recorded manifest nothing checks is not a gate.

Filed by the S43 sprint review, finding N2. Pre-existing rather than caused by
S43. It surfaced because F-X021 went looking for what watches PDF output. The
story decides where it belongs, given that it needs `pdftoppm` and a pinned
Poppler build and so cannot sit in the same place as the hash harness.
**Depends on**: none.
**Test gate**: regression. A deliberate rendering change fails the gate wherever
the story puts it, and a clean tree passes it.

### F-X028, Repair the agent-facing documentation drift (M)
`CLAUDE.md` opens by stating that its instructions override default behaviour,
so an error in it propagates into every future session. Five claims in it are
false today, and two more sit in the command surface and the spec set.

`CLAUDE.md:159-170`, "Known defects being carried", lists three defects and says
"Do not 'fix' these". All three were fixed in M1. `MediaNamer::scan` takes the
maximum occupied suffix, `Document` holds `layout_cache` and
`deterministic_layout_cache`, and Caladea ships `LICENSE-Caladea` and
`NOTICE-Caladea` with `bundled_fonts.rs` correctly recording Apache 2.0. The
entry claiming a false licence notice ships today is the most serious, because
it tells an agent to leave a legal defect alone that does not exist.

`CLAUDE.md:15` puts the `rdocx-*` family on crates.io at 0.2.0. It is 0.7.0.

`CLAUDE.md:41` and `:163` place the bundled fonts at `crates/rdocx-layout/fonts/`.
They live in `crates/oxml-layout/`.

`CLAUDE.md:41`, `CLAUDE.md:60` and `docs/hld/10-bindings-spec.md:249` name a
`bundled-fonts` feature. No manifest defines one. Bundled fonts are compiled in
unconditionally and `system-fonts` is the optional feature, so the wheel-building
instruction in the bindings spec names a flag that cannot be set.

`docs/hld/15-build-and-toolchain.md:229-236` states in the present tense that
the shared-version group "is at 0.6.0", that the Python project and rdocx WASM
literals "are also 0.6.0", and that the incubating manifests are "prepared at
explicit version 0.2.0". The trains are at 0.7.0 and 0.3.0. This is the same
paragraph family F-X025 corrected two sentences of, found while confirming the
WASM publication position for F-X030.

`.claude/commands/verify.md:55-57` runs `cargo test -p rdocx-layout
--no-default-features` and tells the reader to rename the package when the
extraction lands. It landed. `CLAUDE.md`, `AGENTS.md` and the CI matrix all name
`oxml-layout`. Both invocations work and neither is a no-op, 87 tests against
62, so this is one gate document disagreeing with every other record rather than
a broken gate.

F-X025 corrected two instances of the same class in the spec set. These are the
third through the twelfth, which is what makes this a story rather than another
one-off patch. Three of them were found while doing something else, which is the
argument for the test gate below rather than another manual sweep.
**Depends on**: none.
**Test gate**: regression. A test asserts that every path, version and feature
name `CLAUDE.md` and `.claude/commands/verify.md` cite resolves against the
workspace, so the next stale claim fails the gate rather than surviving 40
sprints.

### F-X029, Path-filtered CI jobs (M)
`.github/workflows/ci.yml` defines thirteen jobs and no `paths` filter, so every
job runs on every change. A commit that touches only `docs/` currently runs the
workspace test suite, the MSRV suite, both WASM targets, the Python bindings,
the packaging archive build and the pinned-render fidelity job.

The filters that pay: `presentation-fidelity` needs the PowerPoint and shared
crates, `python-bindings` needs the binding crates, `supply-chain` needs the
manifests and the lockfile, `hash-harness` needs anything that can reach the
sample generator, and `prose` needs only tracked Markdown.

**The trap is required status checks, and this story exists to get it right.**
A job skipped by a `paths` filter never reports, so a required check waits
forever and the pull request can never merge. The fix is a gate job that always
runs and reports on behalf of the filtered set, rather than filtering the
required jobs directly. A story that adds filters without handling this converts
a slow pipeline into a stuck one.

Filters must also fail safe. A filter that is too narrow silently stops running
a gate, which is the same class of defect as F-X021 and F-X025: an instrument
reporting green because it never ran.
**Depends on**: none.
**Test gate**: regression. A test asserts, for each filtered job, a changed path
that must trigger it and a changed path that must not, so narrowing a filter by
mistake fails the suite. A docs-only change reports every required check.

### F-X030, Decouple the npm package versions from the Rust family version (S, archived)

**Archived without being started. Its premise was wrong.**

The story claimed that a JavaScript-only fix to `@tensorbee/rdocx-wasm` or
`@tensorbee/rpptx-wasm` could not ship without versioning a Rust family that had
not changed. There is no shipping. Neither package is published anywhere.

`scripts/test_sprint_workflow.py:1337-1349` asserts that the WASM CI job
contains none of `npm publish`, `npm login`, `npm adduser`, `npm token`,
`wasm-pack publish`, `NODE_AUTH_TOKEN`, `NPM_TOKEN`, `--registry`, `id-token:`,
`git tag` or `gh release`. The job packs a bundler tarball and install-tests it
locally, and that is the whole of it.
`docs/hld/15-build-and-toolchain.md` says the same in prose: registry
publication is "unconfigured and unauthorized", and no WASM or npm package
gained publication authority from any release.

So the version inheritance costs nothing. It would begin to cost something on
the day npm publication is authorised, and not before. Recorded in
`02-scope-and-non-goals.md` as a deliberate position rather than an oversight,
so the next reader does not refile this.

**Do not reopen this without first authorising npm publication.** If that
happens, the work is the version split plus the `ci.yml` assertions at
`scripts/test_sprint_workflow.py:1317-1319` and the lockfile package set the
stable preflight asserts.

### F-X031, Require the CI gate in branch protection (S)

F-X029 creates an always-reporting `ci-gate` that represents the result of the
path-filtered CI graph. S44 deliberately stops at the tracked workflow because
changing GitHub branch protection is an external repository mutation. S58 is
the reviewed operational boundary before the two depth milestones begin. Later
jobs continue to report through the same stable aggregate check.

In S58, inspect the reviewed workflow at the sprint head, confirm that
`ci-gate` is still the one stable aggregate check, and configure the repository
ruleset or classic branch protection to require that exact check. Do not remove
existing protections without an explicit reviewed decision. Bind the evidence
to the repository, branch pattern, ruleset or protection identifier, and the
reviewed sprint SHA.

**Depends on**: F-X029, F-X070.
**Test gate**: integration. A docs-only pull request reports a successful
required `ci-gate` while the filtered expensive jobs stay skipped, and a
selected failing job makes the required gate fail.

### F-X032, Expose complete Word layout results (S)

Expose the cached normal-font `WordLayoutResult` and an uncached caller-font
`WordLayoutResult` from `Document` so third-party renderers can consume
positioned pages together with the exact `FontData` and Word source map used by
layout. `layout` and `layout_with_options` return the shared accepted cache as
`Arc<WordLayoutResult>`, while tracked options remain uncached.
`layout_with_fonts` and `layout_with_fonts_and_options` return owned uncached
results. PDF, raster, and page access borrow the neutral layout from those same
bundles. No new layout engine or font-set cache is introduced.

**Depends on**: F-009, F-151, F-X037.
**Test gate**: regression. Every emitted glyph-run font id resolves to returned
font data, repeated default calls share the accepted layout cache,
caller-only family names and bytes appear in the owned result, and tracked
layout neither populates nor replaces the accepted cache. Public caller-font
options must expose different accepted and tracked revision projections.

### F-X033, Integrate PR 36 ordered body items (S)

Integrate Pedro Assumpcao's PR 36 through the active sprint branch while
retaining the contributor commit and GitHub pull-request record. The additive
native `Document::body_items` reader returns direct document-body children in
source order as paragraph, table, body-level content-control, or preserved
unsupported XML views. Existing recursive paragraph and table accessors retain
their current semantics. Self-closing modeled Word body children normalize to
the same typed ownership as paired elements, while foreign and unsupported
empty children remain raw. Python, WASM, and CLI surfaces remain unchanged.

The submitted checks ran against an older base. Retarget the pull request to
the integrated sprint branch, run current-base GitHub CI, and merge it with a
GitHub merge commit. Maintainer hardening and documentation remain separate
from the contributor commit.

**Depends on**: F-X038.
**Test gate**: integration. An in-code document with interleaved body
paragraphs, tables, content controls, and unmodelled XML opens through the
public facade and `body_items` reports every direct child once in exact source
order. Current-base GitHub CI, the submitted focused test, the full package
gate, and the unchanged hash harness also pass.

### F-X034, Reviewed release notes for every release (S)

Every release tag carries reviewed, human-written release notes rather than
only GitHub's generated commit summary. A canonical `/release-notes TAG`
ceremony reads the release plan, completed delivery records, relevant commits,
and contributor history, then prepares the versioned `CHANGELOG.md` section
with highlights, user-visible additions and fixes, compatibility or migration
guidance, and contributor credit. Its generated agent skill keeps the ceremony
identical across tools. The deterministic workflow CLI checks one exact SemVer
tag section with the complete ordered heading set and renders only its reviewed
body without changing the changelog. Missing, duplicate, semantically empty,
or placeholder sections fail. Raw HTML alone is not meaningful release text.
The publish workflow validates the same source before crates.io publication,
renders it once into runner-temporary storage, byte-compares a fresh render
immediately before GitHub release creation, and passes only that artifact to
`gh release create`.

**Depends on**: F-X025.
**Test gate**: regression. The custom command prepares complete notes from the
reviewed release record, its generated skill is in sync, release-note
extraction returns the exact versioned changelog section for both tag families,
missing or incomplete notes fail, validation precedes every crates.io publish
command, and GitHub can consume only the byte-identical reviewed artifact.

### F-X035, Tag rpptx-v0.4.0 (S)

Prepare and publish the complete incubating family at 0.4.0. This is the first
incubating release containing `oxml-chart`, which is required by the current
stable `rdocx` graph and was not published at 0.3.0. All 15 crates.io packages
move together, `rpptx-wasm` remains unpublished, and the reviewed release notes
name the chart addition, compatibility position, and contributors.

**Depends on**: F-X034, F-X037, F-X038.
**Test gate**: release. The incubating metadata regression, full verification,
22-package dry run, archive inventory, supply-chain gate, and unchanged hash
harness pass. After separate final approval, all 15 crates resolve from
crates.io at 0.4.0 and the GitHub release uses the reviewed notes at the exact
sprint SHA.

### F-X036, Tag v0.8.0 (S)

Prepare and publish the complete stable family at 0.8.0 after the incubating
0.4.0 dependency graph is available. The minor boundary covers the intentional
pre-1.0 low-level revision and field model changes plus the additive document
automation, complete-layout, and ordered-body facade APIs. Only the exact seven
stable crates publish. Python, WASM, npm, PyPI, and incubating publication stay
unauthorised. The reviewed release notes describe the new APIs, fixes,
compatibility boundary, and contributor credit.

**Depends on**: F-166, F-167, F-168, F-X032, F-X033, F-X035, F-X038.
**Test gate**: release. The stable metadata regression, full verification,
22-package dry run, archive inventory, supply-chain gate, and unchanged hash
harness pass. After separate final approval, all seven stable crates resolve
from crates.io at 0.8.0 and the GitHub release uses the reviewed notes at the
exact sprint SHA while PR 36 credit remains visible.

### F-X037, Trace Word glyphs to source paragraphs (M)

Carry format-neutral source spans through shaping, both line-splitting stages,
pagination, and positioned glyph output. `rdocx-layout` returns a typed
`WordLayoutResult` whose result-local side table resolves each source node to a
document, table, nested-table, header, footer, footnote, or endnote paragraph
path. Character ranges use Unicode scalar indices in the selected revision
projection. Generated markers, dynamically evaluated fields, and text whose
display transformation cannot preserve an exact source slice remain
unattributed rather than reporting a false location.

The existing `layout_document` functions retain their `LayoutResult` return
type and discard provenance. `layout_document_with_provenance` and
`layout_document_deterministic_with_provenance` return the Word-specific
bundle. The field model exposes its parsed-complex projection ownership through
`Field::projected_text`, so identical cached and literal text cannot shift a
later range. F-X032 exposes the bundle through cached and caller-font facade
paths, so external renderers receive pages, fonts, and source resolution
together.

This is an intentional low-level pre-1.0 source break for exhaustive
`TextSegment` and `GlyphRun` literals and belongs in the planned 0.4.0 and
0.8.0 release notes. It does not add rendering support for content that the
current layout engine skips.

**Depends on**: F-009, F-151.
**Test gate**: regression. Every attributed glyph run resolves to one exact
Word paragraph path and Unicode-scalar range whose projected text equals the
run text across ASCII, CJK, wrapping, tables, nested tables, headers, footers,
footnotes, endnotes, and both revision views. Both splitting stages preserve
contiguous ranges. Generated markers, evaluated fields, and non-bijective text
transformations remain unattributed. Caller-font and cached layouts carry the
same complete source map, packaged crates remain below 10 MiB, WASM checks
pass, and all 49 hash entries remain unchanged. The repeated-text field
regression proves that parsed complex fields advance projection offsets and
new simple fields do not.

### F-X038, Cache relayout work across document edits (L)

The normal-font path reuses the expensive work an interactive editor repeats
after every document mutation. Bundled plus system fonts are discovered once
per process. File-backed face bytes are shared by canonical file identity.
Shaping uses complete exact keys, and each document retains one synchronized
normal engine with a bounded paragraph cache. Deterministic and caller-provided
fonts remain isolated from the system snapshot.

Only context-independent body paragraphs reuse blocks. The complete context and
key compare styles, theme, embedded fonts, width, revision view, and typed
paragraph content. Numbering, drawings, fields, hyperlinks, media,
relationships, and other traversal-sensitive content bypass reuse. Diagnostics
and exact bounded font traces travel with each block. Whole-layout publication
is transactional, and cached scalar ranges are rebound to the current F-X037
result-local source nodes. Process, shaping, coverage, trace, pending, and
published caches have explicit entry and true retained-byte bounds. Poisoned
process locks recover without disabling later layout.

Issue 39 supplied the profiling, cache decomposition, and prototype. Credit
`@emptinessform` in both release families. The reported 1,144 ms to 101 ms
improvement is evidence, not a machine-independent CI threshold. Normal system
font discovery is a process-lifetime snapshot, so installing or replacing
system fonts requires a process restart. Deterministic and caller-font behavior
does not change.

**Depends on**: F-X037, F-X032.
**Test gate**: regression. A warm normal-font relayout equals a cold result in
pages, fonts, diagnostics, revision view, and resolved source provenance while
rebuilding only the changed safe paragraph. Complete context changes cannot
serve stale blocks, shaping keys never alias different content, process and
engine caches stay bounded and recover from poison, `Document` remains
`Send + Sync`, both WASM targets compile, and all 49 hashes remain unchanged.

### F-X039, Share layout payloads and transfer reusable engines (M)

Remove the remaining deep copies on the interactive layout boundary.
`FontData::data` shares immutable font bytes, and laid-out pages use shared
immutable page frames so a cached result or unchanged pagination tail can be
retained without copying its complete payload. These are intentional low-level
pre-1.0 type breaks. PDF, raster, page access, caller-font layout, and the
Word-specific provenance bundle continue to consume the same data.

An editor that rebuilds a `Document` for undo or redo can transfer reusable
normal-layout work through a checked ownership API. The receiving document
must validate the complete F-X038 context before reading any retained entry,
and a failed or incompatible transfer cannot replace its current engine or
publish a stale result. The design chooses the smallest explicit ownership
surface. It does not expose unchecked cache mutation.

Issue 39 supplied both measured proposals. Credit `@emptinessform` in the next
release notes that contain this work.

**Depends on**: F-X032, F-X037, F-X038.
**Test gate**: regression. Cloning complete layout results shares font bytes and
page frames, while PDF, raster, provenance, diagnostics, and visible output
remain identical. A transferred engine reuses safe work for the same complete
context, rejects or invalidates stale context, remains bounded and poison-safe,
and leaves deterministic and caller-font paths isolated. Both WASM targets,
package dry runs, and the hash harness pass unchanged.

### F-X040, Restart pagination and cache table blocks (L)

Make the reusable normal engine resume pagination from a safe checkpoint before
the first changed block and attach an unchanged tail when the complete pager
state and page boundary match. Checkpoints exist only where no paragraph,
footnote continuation, float, or other carried state crosses the boundary.
Initial reuse may fall back to a full pass for multiple sections or floating
drawings. Environment identity includes section geometry, headers, footers,
notes, styles, numbering, theme, fonts, media, revision view, and every other
input that can change page output.

Table blocks gain the same transactional, diagnostic-preserving, bounded cache
discipline as safe paragraphs. Tables with numbering or note references bypass
reuse until their traversal state can be represented exactly. Before either
cache is trusted, fix the existing paragraph-cache case where inserting an
earlier footnote reference changes a later marker number without invalidating
the cached block. That correctness regression remains independent of the
restart algorithm.

Issue 39 supplied the checkpoint, tail-splice, and table-cache prototypes plus
the footnote-marker observation. Credit `@emptinessform` in the next release
notes that contain this work.

**Depends on**: F-X038, F-X039.
**Test gate**: regression. Warm pagination after edits at the start, middle,
tail, and a page boundary equals a fresh engine in pages, fonts, diagnostics,
provenance, numbering, notes, fields, and outlines while rebuilding only the
bounded affected page range. Insertions, deletions, style and numbering edits,
footnote-marker renumbering, multi-section fallback, floating-drawing fallback,
failed layouts, and table cache bounds all have explicit cold-versus-warm
evidence. The hash harness remains unchanged.

### F-X041, Remove duplicated glyphs at break opportunities (M)

Make one stage own Unicode line-break segmentation and shaping. The current
Word conversion path slices shaped glyph arrays at break opportunities before
the shared line breaker reshapes them again. Approximate glyph slicing is not
valid for ligatures or other non-bijective shaping, and can place a boundary
glyph in both adjacent positioned runs even when the break is not taken.

Preserve exact text, spacing, source spans, hyperlinks, fields, note markers,
and formatting while ensuring every emitted chunk is shaped from exactly its
own text. The correction applies above PDF and raster output so third-party
renderers consuming `PageFrame` see the same fixed runs. Issue 23 and the
additional UAX 14 diagnosis came from `@emptinessform`, who should be credited
in the next release notes that contain the fix.

**Depends on**: F-030, F-104, F-X037.
**Test gate**: golden. Deterministic layout of spaces, hyphens, ligatures,
combining text, CJK, and untaken versus taken break opportunities emits each
source scalar and shaped glyph exactly once with contiguous provenance. The
reported `ttf-parser`, doubled-space, `financial`, and `allocated` cases are
covered through `PageFrame` and both built-in backends. The intentional sample
hash delta is isolated, explained, and reviewed.

### F-X042, Prove headers and footers in PDF output (S)

Close Issue 15 with an end-to-end public regression rather than another
model-only assertion. Author, save, reopen, lay out, and render a document with
default, first-page, even-page, inherited, and multi-section headers and
footers. Verify relationship resolution, `titlePg` selection, page-frame
placement, and final PDF text. If the fixture exposes a remaining drop, fix
only that path. If every case already passes, retain the regression as closure
evidence for the previously unreproduced report.

**Depends on**: F-168, F-X032.
**Test gate**: integration. A readable in-code package passes through the
public `Document` facade and produces the expected header and footer text on
each applicable page in both `WordLayoutResult` and deterministic PDF output.
Blank first or even variants do not borrow defaults, inherited variants remain
visible, unrelated package parts survive, and the hash harness is unchanged.

### F-X043, Reuse bundled-fallback caller-font layouts (M)

Expose a native Word layout path where caller fonts override the deterministic
bundled set and missing families resolve only from bundled fonts. Retain one
private reusable engine for this mode across edits and support undo or rebuild
transfer through an exact-context checked facade. Do not expose raw engine
take or set operations, and do not let this path observe the system-font
snapshot. PRs 40 and 41 supplied the concrete editor use case and prototype.

**Depends on**: F-X039, F-X040.
**Test gate**: regression. An incomplete caller set resolves bundled fallback
families while the strict caller-only path still fails, caller faces win for
the same family, compatible checked transfer records safe hits, font or
document context changes preserve both engines and reject reuse, staged
mutations retain valid work, warm and cold pages, fonts, diagnostics, and
provenance are equal, both WASM targets pass, and all hashes remain unchanged.

### F-X044, Scale paragraph-cache lookup for editors (M)

Remove editor-scale paragraph-cache thrash without weakening F-X040's exact
identity or traversal invalidation. Use a compact fingerprint only as a
prefilter before authoritative typed equality, avoid cloning the complete
paragraph key and linearly removing a hit, and size the bounded cache from
retained-memory evidence on the reported 700-paragraph workload. Optional
timing instrumentation must cost nothing when disabled. PR 41 supplied the
profile and prototype.

**Depends on**: F-X040.
**Test gate**: regression. Forced fingerprint collisions cannot alias typed
paragraphs, unsafe traversal content disables later reads, late failure
publishes nothing, entry and retained-byte bounds hold under eviction, a
700-paragraph warm edit avoids cache thrash, complete warm and cold outputs are
equal, disabled timing adds no runtime work, and the hash harness is unchanged.

### F-X045, Cache headers and footers transactionally (M)

Cache reusable header and footer layout blocks under the same transactional,
diagnostic-preserving, source-rebinding, and retained-memory discipline as safe
body blocks. Exact typed identity covers complete section geometry, referenced
parts, media bytes, revision view, font context, and provenance. First, even,
default, inherited, image, and watermark variants remain distinct. PR 41
supplied the optimization prototype, whose hash-only and unbounded form is not
accepted.

**Depends on**: F-X040, F-X042.
**Test gate**: regression. Safe header and footer blocks hit and replay exact
diagnostics, fonts, and provenance, while part text, media, watermark, page
height, variant, section, or context changes miss. Late failure publishes no
entry, combined entry and retained-byte ceilings hold, warm and cold outputs
are completely equal, and the hash harness is unchanged.

### F-X046, Reuse substituted pages exactly (S)

Retain bounded pristine and field-substituted page pairs so repeated PAGE,
NUMPAGES, and PAGEREF post-processing does not reshape an unchanged page. Reuse
requires exact total-page, bookmark-target, page-content, font, and pristine
page identity, and retained pairs count against the existing restart budget.
PR 41 supplied the optimization prototype.

**Depends on**: F-X040.
**Test gate**: regression. Stable PAGE, NUMPAGES, and PAGEREF pages reuse their
substituted frames, while page-count, bookmark, content, or font changes miss.
Field-free sharing is preserved, eviction respects entry and byte bounds,
complete warm and cold outputs match, and the hash harness is unchanged.

### F-X047, Attribute empty Word paragraphs (S)

Represent an empty Word paragraph with one zero-width empty text segment using
the resolved default font and a source span of `0..0`. This gives interactive
callers a caret target and correct line height without emitting a visible
glyph. Cover body, table, header, footer, footnote, and endnote stories while
keeping provenance and non-provenance layouts structurally compatible. PR 41
supplied the behavior prototype.

**Depends on**: F-X037.
**Test gate**: regression. Every supported empty Word story emits exactly one
zero-width attributed segment with resolved default metrics and the correct
source identity, non-empty paragraphs are unchanged, provenance and ordinary
layouts remain structurally equal, both backends render no new glyph, and the
deterministic hash harness remains unchanged.

### F-X048, Dense form table fidelity (L)

Close Issue 42 and PR 43 on the current hardened layout engine. Dense forms
must retain nested tables as recursively positioned table blocks, distribute
vertical-merge content across its exact grid span, honour `trHeight` rules,
and resolve table-style borders and paragraph properties through the applicable
`basedOn` and conditional style layers. Table-style properties stay
namespace-aware, schema-ordered, and byte-preserved through an unchanged
round trip.

Cell-anchored foreground drawings render in the cell coordinate space, while
`behindDoc` drawings join the page behind layer. Explicit `nil` cell borders
retain their normal suppressing meaning except at the exact outer-table edge
where the pinned Word oracle proves the reported compatibility behavior. Empty
paragraphs use paragraph-mark metrics without emitting glyphs, and the native
paragraph facade can append a run with the mark's direct run properties.

Do not merge or cherry-pick PR 43 as a stack. It contains the superseded PR 41
engine and cache surfaces, conflicts with current main, serializes table-style
properties outside schema order, uses local-name-only parsing for a typed
projection, undercounts new retained cache payloads, and has no focused tests
for the seven reported behaviors. Reimplement the useful behavior against the
transactional caches, exact context identity, source rebinding, and retained
memory ceilings completed in F-X040 through F-X047. Credit `@emptinessform`
for Issue 42, PR 43, the real receipt diagnosis, and the corpus measurements.

**Depends on**: F-X040, F-X045, F-X047.
**Test gate**: golden. A readable in-code dense form covers nested tables,
mixed grid spans, vertical merges, exact and minimum row heights, direct and
conditional table styles, outer and interior `nil` borders, 7pt empty cells,
and foreground and behind-cell anchors. It renders as one page in deterministic
PDF and raster output with the reviewed Word reference geometry, while
round-trip XML, provenance, warm-cold cache equality, transactional failure,
retained-memory bounds, both WASM targets, and the declared isolated hash delta
all pass.

### F-X049, Tag rpptx-v0.5.0 (S)

Prepare and publish the complete incubating family at 0.5.0 after the S52 and
S53 package, layout, and PDF work is complete. The minor boundary covers Agile
encryption, digital signatures, shared layout payloads, corrected shaping,
semantic tagged PDF, PDF/A output, and any shared redaction support. All 15
crates.io packages move together and `rpptx-wasm` remains unpublished.

The reviewed release notes cover only the incubating family. They identify the
issues and pull requests whose shared implementation is present, link the
records, and credit verified reporters and contributors, including
`@emptinessform` for PRs 40 and 41. Each included GitHub issue or pull request
receives a maintainer comment naming the release and the final implementation
boundary. Publication requires its own immediate approval at the reviewed SHA.

**Depends on**: F-172, F-173, F-174, F-175.
**Test gate**: release. The incubating metadata regression, full verification,
22-package dry run, archive inventory, supply-chain gate, WASM isolation, and
declared hash results pass. After separate final approval, all 15 crates
resolve from crates.io at 0.5.0 and the GitHub release body is byte-identical to
the reviewed `rpptx-v0.5.0` changelog section with verified contributor credit.

### F-X050, Tag v0.9.0 (S)

Prepare and publish the complete stable family at 0.9.0 after incubating 0.5.0
is available. The minor boundary contains the S52 encryption, signature,
layout correctness, editor reuse, and provenance work plus S53 signature
creation, accessible PDF, redaction, and dense-form fidelity. Only the exact
seven stable crates publish. Python, WASM, npm, PyPI, and incubating
publication remain unauthorized.

The reviewed release notes link and credit every included external report and
pull request. At minimum this release records Issues 15, 23, 39, and 42 plus
PRs 40, 41, and 43, with verified credit to `@mantissaman` and
`@emptinessform`. Each record receives a maintainer comment stating whether it
landed directly or through a hardened equivalent, naming the release, and
thanking the contributor. PR 43 remains open until F-X048 lands and then
closes as addressed rather than merged. Publication requires a new immediate
approval at the exact reviewed SHA.

**Depends on**: F-172, F-173, F-174, F-175, F-X048, F-X049.
**Test gate**: release. The stable metadata regression, full verification,
22-package dry run, archive inventory, supply-chain gate, binding and WASM
isolation, and declared hash results pass. After separate final approval, all
seven stable crates resolve from crates.io at 0.9.0 and the GitHub release body
is byte-identical to the reviewed `v0.9.0` changelog section with all verified
issue, pull-request, reporter, and contributor credit.

### F-X051, Honor caller-supplied font family aliases (M)

Make the `family` value supplied with a caller font a document-facing alias for
the font's embedded family name. Resolve an exact embedded family first, then a
caller alias, then the existing mapped and generic fallbacks. A label equal to
the embedded family adds no alias and leaves existing callers unchanged.

Expose byte-free alias mappings so many document-facing names can target one
loaded family without cloning the font bytes for every name. Alias identity
belongs to the reusable engine's font context. An unchanged mapping is a no-op,
while a changed mapping invalidates resolution-dependent state without
discarding unrelated valid work. Reimplement Issue 44 and PR 45 against the
current bounded cache and exact-context contracts, and credit `@emptinessform`
in the next release that contains the behavior.

**Depends on**: F-X043.
**Test gate**: regression. Multiple document-facing aliases resolve to the
intended caller font without repeated bytes, exact embedded-family requests
retain priority, and unmapped requests keep the existing fallback order.
Unchanged aliases reuse safe work, changed aliases miss the affected caches,
warm and cold pages, fonts, diagnostics, and provenance are equal, both WASM
targets pass, and the deterministic hash harness remains unchanged.

### F-X052, Restore interactive relayout performance (L)

Close Issue 46 on the hardened reusable layout engine. A generated 700
paragraph, 14 table mixed Korean and Latin document must no longer pay
whole-document `Debug` formatting, deep copies of unchanged page frames, or
full retained-context cloning on each body-only edit. Restart and paragraph
identities may use cheap stable prefilters, but exact typed equality remains
the collision authority. Unchanged raw and substituted page frames retain
their shared ownership across restart and tail attachment.

Checked transfer must accept a restored document whose body changed while its
styles, numbering, sections, related stories, theme, fonts, caller aliases,
revision view, and other retained-work inputs remain equal. It must still
reject every real context change without consuming either engine. The faster
path keeps transactional publication, complete invalidation, bounded memory,
diagnostic replay, current provenance, deterministic font isolation, and the
semantic `MarkedContent` structure introduced by F-173.

Use the Issue 46 workload and the `svg-poc-0.8` reference implementation as an
interleaved A/B oracle. The gate covers document load, a mid-document typing
edit, checked undo transfer, and table mutation through native and bundled
fallback paths. Credit `@emptinessform` for the report, measurements, and
candidate-build verification in the next release containing the correction.

**Depends on**: F-X039, F-X040, F-X043, F-X044, F-X045, F-X046, F-173,
F-X048, F-X051.
**Test gate**: regression. Instrumented tests prove a one-paragraph edit does
no whole-document debug serialization or deep copy of unchanged prefix and
tail pages, reports cache hits for every unchanged safe block, rebuilds only
the affected restart region, and accepts an exactly compatible restored-body
transfer. Warm output remains exactly equal to a fresh engine in pages,
structure, fonts, diagnostics, provenance, numbering, notes, fields, and
outlines. Retained and pending memory remain bounded, both WASM targets pass,
and interleaved release measurements for load, typing, undo, and table mutation
are no more than 1.25 times the reference on the same machine and workload.

### F-X053, Complete layout migration and contribution records (S)

Finish the documentation and GitHub record work left by Issues 44 and 46 and
PR 45. Amend the v0.9.0 compatibility section and its published GitHub release
body to state that `PositionedElement` is non-exhaustive and visible content is
nested under `MarkedContent`. External backends must recurse through
`MarkedContent::children` or use `oxml_layout::walk` when consuming
`PageFrame::elements`.

After F-X052 passes, close Issue 44 and PR 45 as addressed by the hardened
F-X051 implementation rather than merged, and close Issue 46 with both the
performance correction and migration-note evidence. Preserve authenticated
`@emptinessform` credit and all three record links for the next stable release
that contains F-X051 and F-X052. The confirmation comments on Issues 39 and 42
are acceptance evidence only. The note-operation regression is gone and the
dense-form corpus is covered, so neither closed issue gains duplicate scope.

**Depends on**: F-X051, F-X052.
**Test gate**: integration. The tracked v0.9.0 changelog section and published
release body are byte-identical after the compatibility correction, the note
names both supported recursive traversal choices, Issue 44 and PR 45 cite the
F-X051 implementation, Issue 46 cites F-X052 and the migration correction,
Issues 39 and 42 remain closed, and the next stable contribution inventory
retains the authenticated reporter and contributor credit.

### F-X054, Integrate PRs 47 through 52 (L)

Audit the six open reader contributions from authenticated contributor
`@pedroassumpcao` against current main, then land each supported outcome either
directly or as a hardened equivalent. PRs 47, 48, and 49 expose ordered cell,
run, hyperlink, and paragraph children without flattening nested tables,
content controls, revisions, fields, notes, comments, bookmarks, drawings, or
preserved XML. PR 50 exposes stable facts for unsupported body content without
inventing raw bytes for modeled constructs. PR 51 preserves producer-defined
numbering formats, and PR 52 rejects undecodable visible text instead of
silently substituting an empty string.

The ordered iterators must remain borrowed, source ordered, bounded by retained
document state, and namespace aware. Open-ended public item enums are
non-exhaustive before the eventual 1.0 boundary. Unsupported XML classification
must use the existing XML parser and in-scope namespace declarations rather
than a new ad hoc byte scanner. The PR 51 public `ST_NumberFormat` change
removes `Copy` and adds retained producer values, so its source incompatibility
is deliberate and must be explicit in the next pre-1.0 compatibility notes.
Every deviation
from an original patch is recorded with the reason, and all six direct
pull-request links and specific contribution outcomes remain in the v0.10.0
inventory.

Do not merge the GitHub pull requests merely to claim attribution. Integrate
the reviewed code through the repository lifecycle. After v0.10.0 publishes and
its body verifies, post one release-bound maintainer comment to each pull
request stating whether it landed directly or through a hardened equivalent,
thank `@pedroassumpcao`, and close the record without a merge if that is the
truth.

**Depends on**: F-X033.
**Test gate**: regression. Source-built documents prove exact direct ordering
for body, cell, paragraph, hyperlink, and run children across every supported
typed variant and preserved XML boundary. Prefix aliases, inherited namespace
scope, modeled unsupported facts, producer-defined numbering formats,
undecodable ordinary and deleted text, save and reopen equality, exhaustive
public documentation, and the unchanged legacy flattened accessors all pass.
The full stable API diff identifies the intentional PR 51 incompatibility and
no unreviewed breaking change.

### F-X055, Tag v0.10.0 (S)

The immutable v0.10.0 attempt prepared the exact seven-package stable family
after the M18 writers and F-X054, with the intentional pre-1.0 compatibility
boundary documented in its reviewed notes. The annotated tag was created at
the reviewed S56 SHA, and the workflow published `rdocx-opc` and `rdocx-oxml`.
Package verification then stopped at `rdocx-layout` because its source used a
shared layout API newer than the published 0.5.0 shared family. The other five
stable packages and the GitHub release were not published.

The v0.10.0 tag and two registry entries remain immutable. No contribution
notification or PR 47 through 52 closure is attributed to that partial
attempt. F-X056 publishes the required shared family at 0.6.0, and F-X057 owns
the coherent seven-package stable recovery at 0.10.1, including the reviewed
notes, contributor notifications, and authorized PR closures. Python, WASM,
npm, PyPI, and incubating publication were not authorized by the v0.10.0 tag.

**Depends on**: F-180, F-181, F-182, F-X051, F-X052, F-X053, F-X054.
**Test gate**: release. Preparation, full verification, package dry runs,
binding isolation, notes, inventory, and the declared hash result passed at the
reviewed SHA. Publication did not complete because the shared registry graph
could not verify `rdocx-layout`. The immutable partial result is the input to
the F-X056 and F-X057 recovery gates, not a completed stable-family release.

### F-X056, Tag rpptx-v0.6.0 (S)

The complete 15-package incubating family is published at 0.6.0 from reviewed
SHA `55fb2f54caf91d7dedc8936b4c7b116354590628` before the stable release retry.
The v0.10.0 publication attempt proved that the stable source
graph uses shared layout APIs added after the immutable 0.5.0 registry
boundary. `rdocx-layout` therefore cannot verify against crates.io until the
current shared family has its own reviewed release.

Move all 15 publishable incubating manifests, the 15 workspace pins, the
sixteenth preparation-only manifest, lockfile records, README requirements,
WASM metadata, CI
literals, release regressions, and the reviewed changelog section to 0.6.0.
Keep the stable family at 0.10.0 while this separate tag publishes. The exact
registry set, owners, annotated tag, release body,
and selected-family contribution notifications verify before F-X057 starts.

**Depends on**: F-X051, F-X052, F-X053, F-X054.
**Test gate**: release. All 15 incubating registry entries resolve at 0.6.0 from
the reviewed SHA, their owners match the authenticated registry inventory, the
GitHub release body is byte-identical to the reviewed notes, every included
external record receives its reviewed notification, and no stable 0.10.1
package publishes from this tag.

### F-X057, Tag v0.10.1 (S)

The stable workspace and all seven stable packages are published at 0.10.1
from reviewed SHA `ae0dcb162a7805e59e5890464b226765645ad547` after the
immutable partial v0.10.0 attempt. Stable workspace pins, binding metadata,
README requirements, CI literals, lockfile records, and release regressions
remain coherent at that version. Every shared dependency is pinned to the
verified incubating 0.6.0 family from F-X056.

The 0.10.1 notes describe the complete stable outcome and the v0.10.0 partial
publication accurately. The two registry packages already present at 0.10.0
remain immutable. All nine reviewed stable release comments are verified, and
PRs 47 through 52 are closed unmerged with their hardened-equivalent status.

**Depends on**: F-180, F-181, F-182, F-X051, F-X052, F-X053, F-X054, F-X056.
**Test gate**: release. All seven stable registry entries resolve at 0.10.1
against incubating 0.6.0 dependencies, their owners match the authenticated
registry inventory, the annotated tag targets the reviewed SHA, the GitHub
release body is byte-identical, all nine stable contribution notifications are
verified, and PRs 47 through 52 close with their reviewed hardened-equivalent
status.

### F-X058, Shared multilingual text substrate (L)

The shared layout family must own one complete text contract before stable Word
consumers can use language-aware hyphenation, complex-script shaping, or
bidirectional layout. Add conditional-hyphen opportunities, script and font
segmentation, cluster and offset preservation, complex-script line boundaries,
paragraph and run direction, and line-local visual ordering in the existing
incubating layout, drawing, PDF, and Presentation paths. Add the approved
deterministic multilingual fonts and legal files without changing legacy Latin
output. Stable Word property parsing, facade authoring, and final Word oracle
acceptance remain in F-198, F-199, and F-200.

**Depends on**: F-196, F-197, F-X061.
**Test gate**: regression. Shared deterministic tests prove conditional
hyphens, exact logical source spans, cluster-safe Arabic and Indic shaping,
Thai and CJK breaking, bidi visual order, searchable logical text, and
unchanged legacy Latin hashes.

### F-X059, Tag rpptx-v0.7.0 (S)

The complete 15-package incubating family is published at 0.7.0 after F-X058
from the annotated `rpptx-v0.7.0` tag at reviewed SHA
`1b076c16fb494fe47b054d761e061181a1ea0b15`.
Every incubating manifest, workspace pin, lock record, README requirement, CI
literal, release regression, and the unpublished `rpptx-wasm` preparation
carrier moves together. The stable family stays at 0.10.1, and the immutable
`rdocx-layout@0.10.1` registry graph continues to resolve
`oxml-layout@0.6.0`. The published 0.7.0 family is the registry boundary that
F-198, F-199, and F-200 must compile and run against.

**Depends on**: F-X058.
**Test gate**: release. All 15 incubating registry entries resolve at 0.7.0
from the reviewed SHA, their owners match the authenticated registry inventory,
the tag and GitHub release body match the reviewed evidence, every selected
external record receives its reviewed notification, and no stable package is
published.

### F-X060, Tag v0.11.0 (S)

The immutable v0.11.0 attempt prepared the stable workspace and exact
seven-package family at reviewed SHA
`25350d000ed7ed96bf4f6e371f01f8fbc8e2cec4`. The annotated `v0.11.0` tag
targets that SHA. The release workflow published `rdocx-opc` and
`rdocx-oxml`, then stopped while verifying `rdocx-layout` because current
stable source uses `TextSegment.direction`, which is newer than the published
`oxml-layout@0.7.0` registry contract. The other five stable packages and the
GitHub release were not published.

No contribution notification is attributed to the partial attempt. Issues 53
and 54 and PRs 55 through 58 remain open. F-X068 publishes the required shared
family at 0.8.0, F-X069 owns the coherent seven-package stable recovery at
0.11.1 and its six leave-open notifications, and F-X070 owns the separately
approved post-recovery yank of the two incomplete 0.11.0 registry entries. The
v0.11.0 tag is never moved or deleted. Python, WASM, npm, and PyPI packages
remain outside publication authority.

**Depends on**: F-198, F-199, F-200, F-202, F-X059, F-X062, F-X063, F-X064, F-X065, F-X066, F-X067.
**Test gate**: release. Preparation and every local gate passed at the reviewed
SHA. Publication did not complete because the shared registry graph could not
verify `rdocx-layout`. The immutable partial result is the input to F-X068,
F-X069, and F-X070, not a completed stable-family release.

### F-X068, Tag rpptx-v0.8.0 (S)

The complete 15-package incubating family is published at 0.8.0 from the
immutable annotated `rpptx-v0.8.0` tag at reviewed SHA
`7f4414b0aeef1ec2cbae75fcb5aa96ab6dee6d70`. It supplies the additive
`TextSegment.direction` contract required by stable source after the immutable
0.7.0 shared release. All 15 registry entries resolve under sole owner
`mantissaman (Atul Sharma)`, the release body matches the reviewed notes, and
`rpptx-wasm@0.8.0` remains absent from crates.io. The stable family is published
at 0.11.1 and pins this shared boundary.

**Depends on**: F-200, F-X064, F-X065, F-X066, F-X067.
**Test gate**: release, passed. All 15 incubating registry entries resolve at 0.8.0
from the reviewed SHA, their owners match the authenticated registry inventory,
the annotated tag and GitHub release body match the reviewed evidence,
`rpptx-wasm@0.8.0` is absent, and no stable package publishes from this tag.

### F-X069, Tag v0.11.1 (S)

The complete stable recovery is published at 0.11.1 against the published
shared 0.8.0 family from the immutable annotated `v0.11.1` tag at reviewed SHA
`5a850ce9ae6c31f8365594ed2970193266f8b2a6`. Every stable carrier, internal pin, lockfile record,
Python metadata value, WASM contract literal, CI identity, README requirement,
release regression, and reviewed changelog section is at 0.11.1. Every shared
dependency remains pinned to 0.8.0. The release publishes exactly `rdocx-opc`,
`rdocx-oxml`, `rdocx-layout`, `rdocx-html`, `rdocx-pdf`, `rdocx`, and
`rdocx-cli` in dependency order.

The published notes describe the partial v0.11.0 attempt accurately. The
selected contribution inventory credits authenticated `@emptinessform` for
Issues 53 and 54 and authenticated `@pedroassumpcao` for PRs 55 through 58.
Each record has exactly one release-bound thank-you and remains open.

**Depends on**: F-198, F-199, F-200, F-202, F-X062, F-X063, F-X064, F-X065, F-X066, F-X067, F-X068.
**Test gate**: release, passed. All seven stable registry entries resolve at 0.11.1
against incubating 0.8.0 dependencies, their owners match the authenticated
registry inventory, the annotated tag targets the reviewed SHA, the GitHub
release body is byte-identical to the reviewed notes, and all six leave-open
notification URLs verify.

### F-X070, Yank incomplete v0.11.0 packages (S)

After the complete v0.11.1 family verifies, remove the two incomplete v0.11.0
registry entries from ordinary dependency selection without rewriting release
history. After separate final approval, yank exactly `rdocx-opc@0.11.0` and
`rdocx-oxml@0.11.0`. The cleanup is complete. The annotated `v0.11.0` tag
remains immutable, no v0.11.0 GitHub release exists, and the other five 0.11.0
packages never existed. Complete coherent stable releases remain live and
unyanked. The cleanup changes no other registry version, tag, release,
notification, issue, pull request, or external contribution-record state.
Normal local sprint ledgers, progress notes, review artifacts, and handoff
records still advance through the feature workflow.

**Depends on**: F-X069.
**Test gate**: integration. crates.io readback reports the two incomplete
0.11.0 entries yanked, the other five absent, and all seven 0.11.1 entries
live and owned by the authenticated publisher. The immutable v0.11.0 tag still
targets the reviewed partial-attempt SHA and no v0.11.0 GitHub release exists.

### F-X061, Support staged dependency checkpoints in run-sprint (S)

`/run-sprint` detects when a later wave depends on an integrated and reviewed
F-ID that is not completed, then uses a resumable checkpoint before that
consumer. The route verifies and completes the dependency prefix, commits its
clean review evidence, records review at that resulting HEAD, reruns full
verification, and returns the same sprint state to implementation. A release
dependency extends that route with preparation, publication, and its separate
approval. Review evidence remains bound to the prefix, prepared release,
post-publication evidence, and final closure HEADs without a self-confirming
review loop. Resuming an existing run refreshes canonical title and size
metadata and discovers new F-IDs without discarding state, ownership, worker,
review, or verification facts.

**Depends on**: none.
**Test gate**: regression. The workflow contracts, A to B to C state regression,
and phase regression prove ordinary and release dependency checkpoints can
return to implementation before the final close-preflight without weakening
release approval or HEAD-bound evidence.

### F-X062, Reuse restart pagination with notes and headers (M)

The restart paginator admits documents with footnotes, endnotes, headers, and
footers when their retained context and body note-reference sequence are
exactly equal. It restarts only at note-clean page boundaries. Changed related
stories, changed note references, note-bearing tables, and other
traversal-sensitive content retain conservative full fallback. Endnote pages
append exactly once after a complete restarted body or arrive through an exact
cached tail. F-202 separately owns the 1,024-page capacity.

**Depends on**: F-202.
**Test gate**: regression. Source-built 700-paragraph note and header/footer
workloads retain bounded page work and exact warm-versus-fresh output, while
changed related stories and dirty note continuations invalidate reuse.

### F-X063, Avoid duplicate caller-font byte comparisons (S)

Issue 54 isolates a WASM relayout regression to a second exact comparison of
caller font bytes. `FontManager::load_additional_fonts` already performs the
authoritative ordered family-and-byte comparison. Normal warm relayout uses a
private font-elided retained-context comparison only after the font manager
reports that exact set unchanged. The retained context keeps exact bytes, and
checked engine transfer retains the complete ordered family-and-byte check.
Equal-length changed bytes invalidate both normal reuse and checked transfer.

**Depends on**: F-X052.
**Test gate**: regression. Five generated caller fonts totalling about 22 MiB
and 40 aliases perform zero repeated retained-context font-byte work on warm
layout, same-length changed bytes still invalidate reuse, checked transfer stays
exact, and warm output equals fresh output across positioned pages, font data,
diagnostics, outlines, provenance, and PDF bytes.

### F-X064, Accept whole-valued decimal table measurements (S)

PR 55 supplies the Word-produced `9345.0` compatibility case. The existing
signed integer projection uses one exact string parser for table widths, cell
widths, table indents, and default cell margins. It accepts integers and
decimals whose nonempty fractional portion contains only zeroes, then
checked-parses the integer portion into `i32` without floating point. Missing
values retain their existing default. Fractional decimals, exponent forms,
empty fractions, overflow, malformed input, percentages, and universal
measures fail explicitly rather than becoming zero. The latter two remain
unsupported union arms until a lossless public model is designed.

**Depends on**: F-X059.
**Test gate**: regression. Namespace-aware parser and canonical round-trip
tests cover every table-width site, negative lexical forms, unsupported union
arms, and the current Word corpus with 49 of 49 output hashes unchanged.

### F-X065, Expose tracked table grid changes (S)

PR 56 exposes the historical grid carried by `w:tblGridChange`. Recognize the
grid, active columns, and historical change by WordprocessingML namespace URI,
preserve exactly one change subtree after active columns in schema order, and
fail closed on a duplicate modeled change. Foreign same-local children remain
unmodelled with their exact bytes preserved. The active columns remain the only
layout grid. Native callers can query `TableRef::has_grid_change()`, while the
historical bytes remain inspection and round-trip data. The public low-level
grid fields are an intentional pre-1.0 exhaustive-literal source impact.

**Depends on**: F-X064.
**Test gate**: regression. Aliased and foreign namespace cases, duplicate
rejection, package save-reopen, and layout prove the historical grid is
preserved without changing active column widths or the 49 output hashes.

### F-X066, Classify legacy VML horizontal rules (S)

PR 57 adds a native reader classification for an unambiguous legacy horizontal
rule. Recognize a WordprocessingML `pict` containing exactly one VML `rect`
whose Office `hr` attribute is enabled by expanded namespace URI, not lexical
prefix. Accept the VML true forms `t` and `true`, and preserve and expose the
exact raw bytes. Numeric `1`, false, missing, malformed, foreign,
multiple-shape, visible-child, and ambiguous input remains `UnsupportedXml`.
Classification occurs once at the OXML parse boundary and records a compact
semantic flag in the existing raw-child position sidecar. Ordinary modeled
runs retain no namespace scope, and run equality includes the classification.
This story does not add layout or rendering support.

**Depends on**: F-X065.
**Test gate**: regression. Canonical and aliased positive cases, adversarial
foreign and ambiguous cases, public-literal and equality compatibility,
item-order preservation, package save-reopen, and
the current Word corpus pass with 49 of 49 output hashes unchanged.

### F-X067, Prime Word fidelity Cargo dependencies (S)

PR 58 at source SHA `c8fed1d1268fd765d602bac2da6524900c1c1cfd`
identifies that a cold hosted runner can reach the intentional locked offline
`rdocx` build before the complete Cargo graph is present. The Word fidelity job
runs exact `cargo fetch --locked` after its pinned Rust cache and before the
corpus harness. The harness remains locked and offline, so network preparation
stays explicit and render evidence cannot depend on an incidental warm cache.
Exact workflow order, cardinality, and mutation regressions harden the direct
submitted outcome. PR 58 remains open and unchanged. Contribution-hosted run
`33025657609`, Word job `98366252284`, proves the cold path and uploads both
required evidence files as one nonempty artifact.

**Depends on**: F-X064.
**Test gate**: regression. Workflow tests reject missing, unlocked, duplicated,
misplaced, or wrong-job dependency priming. The current pinned Word corpus and
PR 58 hosted run emit nonempty evidence, and all 49 output hashes remain
unchanged. The integrated hosted Word job remains a sprint-completion rider.

### F-X071, Integrate PRs 61 through 64 (L)

Adopt the current reviewed outcomes of PRs 61 through 64 as one current-tree
Word reader integration while retaining authenticated contributor credit.
The adopted contributor heads are `7c40c2e`, `fa48a39`, `60bc663`, and
`5cb5cba` from `@pedroassumpcao`, followed by separately labelled maintainer
hardening on the F-X071 worker branch.
Expose hyperlink and drawing safety facts, document and table completeness
facts, numbering and effective-formatting facts, and tracked insertion and
field facts. Harden the submitted table reader so retained XML carries every
required ancestor namespace binding and malformed row revision markers remain
in their schema slots. Harden effective numbering so the explicit or default
paragraph style identity is used consistently for style and numbering-level
resolution. Audit the bounded nested-revision and complex-field additions at
the exact adopted source SHA before integration. No reader fact may give typed
meaning to a foreign-namespace lookalike or weaken unmodelled XML preservation.

**Depends on**: none.
**Test gate**: regression. Focused namespace, schema-order, default-style,
revision-depth, and reader-projection fixtures pass after save and reopen, the
complete Word suites pass, and all 49 output hashes remain unchanged.

### F-X072, Keep paragraph caching across note references (M)

Keep paragraph-cache reads available after an otherwise safe paragraph that
contains a footnote or endnote reference. The cache key continues to include
the complete typed paragraph and revision view. Base cache-context reuse is
separate from exact footnote and endnote equality, so a changed reference ID or
note part invalidates each affected paragraph entry without poisoning later
safe paragraphs. Full restart and related-story caches still require exact note
parts. Fields, numbering, drawings, raw children, and other unsupported
paragraph-cache content remain conservative.

**Depends on**: F-X062.
**Test gate**: regression. A 700-paragraph document with one early footnote or
endnote reference records 699 paragraph-cache hits and one rebuild after a
later paragraph edit. Warm and fresh layouts are byte-for-byte equal. Changing
the reference or note part invalidates the required entry, and existing unsafe
content remains excluded.

### F-X073, Restart ordinary-prose pagination within the aggregate cache (L)

Permit restart-pagination records for ordinary multi-line prose, headings, and
keep-together paragraphs when the complete checkpoint state already represents
their effects. Continue to reject unrepresented numbering, drawings,
multilingual state, raw content, and other unsafe inputs. Field-bearing blocks
retain substitution pairs but receive no pagination checkpoints. Charge restart
records against the actual paragraph, table, header or footer, and restart
cache bytes under the existing aggregate budget rather than an independent
8 MiB ceiling. The existing entry caps and exact context fingerprints remain
fail-closed.

**Depends on**: F-202, F-X062, F-X072.
**Test gate**: regression. A 700-paragraph ordinary-prose document containing
a heading publishes a restart candidate larger than 8 MiB when the aggregate
remains below 64 MiB. Late edit, insert, delete, and undo layouts reuse bounded
work and remain byte-for-byte equal to fresh layout. A candidate above the
aggregate budget is rejected without changing output.

### F-X074, Tag rpptx-v0.9.0 (S)

The completed M21 PresentationML depth boundary is published as the exact
15-package incubating family at 0.9.0 from immutable annotated tag
`rpptx-v0.9.0` at reviewed SHA
`45b4f277ff5fd6d1b032e929c5dcee7fb9d2c550`. Every registry entry reports sole
owner `mantissaman (Atul Sharma)`, the GitHub release body is byte-identical to
the reviewed notes, and `rpptx-wasm@0.9.0` remains absent from crates.io.

The reviewed changelog covers collaboration, security, timing, media,
SmartArt, interchange, package variants, notes and handouts, animated export,
and bounded HTML and PDF import. The selected-family contribution inventory is
empty. Disposable CI proof PRs 59 and 60 have no shipped user outcome. PRs 61
through 64 and Issues 65 through 67 remain attributed only to the stable Word
family.

**Depends on**: F-213, F-214, F-215, F-216, F-217, F-218, F-219, F-220,
F-221, F-222, F-223, F-224, F-225, F-226, F-227, F-X068.
**Test gate**: release, passed. All 15 incubating registry entries, their owner,
the annotated tag target, release-body bytes, stable exclusion, and absent
`rpptx-wasm@0.9.0` verified after separately approved publication.

### F-X075, Preserve restart pagination across page-spanning paragraphs (M)

Keep the recorded pagination pass when an otherwise eligible ordinary-prose
paragraph spans a page boundary. A split continuation still creates no
checkpoint inside the paragraph. The next checkpoint may be recorded only
after the whole paragraph completes and the existing note, wrap, and resolved
state is clean. Numbering, drawings, raw XML, fields, unsafe tables,
backgrounds, multiple sections, dirty note state, and every other existing
restart exclusion remain fail-closed.

Remove the document-wide split veto that discards the completed recorded pass
and immediately paginates the whole document again. Retain the existing exact
context fingerprints, aggregate cache budget, checkpoint bounds, and
transactional publication. This is the hardened fix for Issue 67 and does not
add a mid-paragraph continuation model or a public API.

**Depends on**: F-X073.
**Test gate**: regression. A deterministic 175-paragraph source-built document
whose four-line paragraphs span 16 pages completes one recorded pass, retains
a restart record, and records no checkpoint inside a paragraph. Ten warm
middle edits produce 174 paragraph-cache hits and one rebuild, paginate only a
bounded affected page range, and equal fresh layout exactly. Late edit,
insert, delete, undo, note-bearing split, and displayed page-number footer
cases remain exact. Existing unsafe inputs still reject restart publication.
An interleaved release-mode comparison for the 175 and 700 paragraph native
and bundled-fallback paths is no worse than 1.25 times v0.11.1 and at most 0.75
times the pinned `0582da0` regression median. Each timing run first
authenticates the complete measured crate graph and exact injected harness by
content manifest. Reference runs also authenticate their pinned commit.

### F-X076, Tag v0.12.0 (S)

Publish the reviewed stable Word outcomes added after v0.11.1 as the exact
seven-package stable family at 0.12.0. Move every stable manifest, workspace
pin, lock record, README requirement, source assertion, CI literal, Python and
WASM metadata carrier, workflow preflight, and release regression in lockstep.
Keep the shared OOXML and PowerPoint family at its separately published 0.9.0
boundary. Python, WASM, npm, and PyPI remain outside publication authority.

The reviewed changelog credits Pedro Assumpcao for PRs 61 through 64 and
`@emptinessform` for Issues 65 through 67. Each outcome landed through the
maintained hardened equivalent. After successful publication and release-body
verification, post one specific thank-you comment to each record. Leave every
record's open or closed state unchanged, including open Issue 67.

**Depends on**: F-X074, F-X075.
**Test gate**: release. After one clean full verification and sprint review at
the exact prepared SHA, `/release v0.12.0` obtains separate final approval and
publishes exactly `rdocx-opc`, `rdocx-oxml`, `rdocx-layout`, `rdocx-html`,
`rdocx-pdf`, `rdocx`, and `rdocx-cli`. Every registry entry, owner, tag target,
release-body byte, selected-family exclusion, and all seven notification URLs
must verify before completion.

### F-X077, Share strict XML lexical validation (M)

The F-236 embedded scanner, the F-237 glossary parser, and the F-237
package-story scanner each carry independent XML 1.0 lexical validation for
declarations, literal characters, references, names, namespace declarations,
expanded attributes, and processing instructions. S68 sprint review pass 1,
`.claude/reviews/S68-sprint-review-pass-1.md`, finding S1, found that the three
copies make every security correction a three-site change and review burden.

Move the format-neutral checks to the lowest existing shared crate that all
three consumers already use. Keep owner-specific document roots, schema
positions, error variants, and diagnostic labels local. Do not add a new crate,
parser model, trait, generic, feature, or permissive recovery path.

**Depends on**: F-236, F-237.
**Test gate**: regression. The existing embedded, glossary, and package-story
malformed XML matrices all execute through one shared lexical validator, keep
their current error surfaces, and retain byte-identical mutation rollback.
Removing any shared declaration, character, reference, name, namespace, or
processing-instruction check makes at least one matrix fail.

### F-X079, Tag rpptx-v0.10.0 (S)

The shared strict XML lexical validator required by the stable M22 Word family
is published as the exact 15-package incubating family at 0.10.0. Every
incubating manifest, workspace pin, lock record, README requirement, source
assertion, CI literal, workflow preflight, release regression, and the
unpublished `rpptx-wasm` preparation carrier moved in lockstep. Stable source
dependency pins use the published shared 0.10.0 boundary without changing the
stable family version or granting it publication authority.

The exact `rpptx-v0.10.0` release notes come from the reviewed selected-family
diff and contribution inventory. That diff contains the shared lexical
validator, baseline-aware inline groups, and Word glossary package constants.
No external issue or pull request belongs to those selected changes, so the
reviewed contribution inventory is empty. Stable Word, Python, WASM, npm, and
PyPI packages remain outside publication authority. The immutable annotated
tag `rpptx-v0.10.0` targets reviewed SHA
`1e409c553b950eb8029e3e78e39ff775f18ba3ab`, and every registry entry reports
sole owner `mantissaman (Atul Sharma)`.

**Depends on**: F-X077, F-X080.
**Test gate**: release, passed. Exactly the 15-package incubating family is
published. Every
registry entry, owner, annotated tag target, GitHub release-body byte,
stable-family exclusion, absent `rpptx-wasm@0.10.0`, and applicable
contribution notification URL must verify before completion.

### F-X080, Restore CI release readiness (S)

Restore the hosted release gates that drifted from their reviewed inputs. The
`oxml-layout` package job must compare against every bundled Noto font and legal
file. The checksum-pinned Pandoc 3.10 installer must admit its reviewed
162,406,703-byte extracted archive under a 160 MiB ceiling. It skips without
materializing only the exact `pandoc-lua -> pandoc` and
`pandoc-server -> pandoc` aliases and rejects every other unsupported member
type. The Python adapter must compile exhaustively against the current native
`rdocx::Error` surface without exposing new MHTML or embedded-mutation methods.

**Depends on**: F-X077, F-239.
**Test gate**: regression. Mutation-sensitive workflow tests fail if any Noto
font or legal file is removed from the expected package inventory, if the
Pandoc extracted-size ceiling falls below the authenticated payload, if either
exact Pandoc alias changes, if another unsupported member type is accepted, or
if either current native error mapping is omitted. The reconstructed package,
Pandoc, and Python binding CI commands all pass before release preparation.

### F-X078, Tag v0.13.0 (S)

The immutable v0.13.0 attempt prepared the reviewed M22 Word-depth outcomes as
the exact seven-package stable family. The annotated tag targets reviewed SHA
`05332b17f481741e7d5ab4e39699c6d1536475af`. The workflow published
`rdocx-opc`, `rdocx-oxml`, `rdocx-layout`, `rdocx-html`, and `rdocx-pdf`, then
stopped while verifying `rdocx`. F-238 added four public Word main content-type
constants after the immutable shared 0.10.0 release, so the packaged facade
could not compile against the registry `oxml-opc` API. `rdocx`, `rdocx-cli`,
and the GitHub release were not published.

The tag and five registry entries remain immutable. F-X081 publishes the
complete shared 0.11.0 family containing the F-238 constants. F-X082 publishes
the coherent seven-package stable recovery at 0.13.1. Python, WASM, npm, and
PyPI remain outside publication authority. Issue 69 is a valid post-release
paragraph-cache performance follow-up, but no Issue 69 change is part of this
partial attempt or its recovery releases.

**Depends on**: F-238, F-239, F-X077, F-X079.
**Test gate**: release. Preparation and every local gate passed at the reviewed
SHA. Publication did not complete because the registry `oxml-opc@0.10.0`
contract lacks the F-238 constants used by packaged `rdocx`. The immutable
partial result is the input to F-X081 and F-X082, not a completed stable-family
release.

### F-X081, Tag rpptx-v0.11.0 (S)

The exact 15-package shared OOXML and PowerPoint family is published at 0.11.0
from immutable annotated tag `rpptx-v0.11.0` at reviewed SHA
`0b6bd622f8a14189d7d1281d011f81319ef8ad2a`. The only selected source change
since `rpptx-v0.10.0` is the additive `oxml-opc` Word main content-type
vocabulary required by F-238. All publishable incubating manifests, workspace
pins, lock records, README requirements, source assertions, CI literals,
release regressions, and the unpublished `rpptx-wasm` preparation carrier move
in lockstep. Stable carriers remain at 0.13.0 for the separate recovery.

Preserve the immutable partial v0.13.0 tag and registry entries. Do not rerun
its workflow or publish a partial shared patch. Prepare exact selected-family
notes and an evidence-derived contribution inventory. Stable Word, Python,
WASM, npm, and PyPI packages remain outside publication authority.

**Depends on**: F-238, F-X079, F-X080.
**Test gate**: release, passed. All 15 shared and PowerPoint registry entries
resolve at 0.11.0 under the authenticated sole owner. The annotated tag,
byte-identical release body, stable-family exclusion, absent
`rpptx-wasm@0.11.0`, and empty contribution inventory verify. F-X082 is
eligible to start.

### F-X082, Tag v0.13.1 (S)

The exact seven-package stable family is published at 0.13.1 from immutable
annotated tag `v0.13.1` at reviewed SHA
`c391d12422c288be5db314bad8338dd08bb47d9a`. Every stable version carrier,
internal pin, lock record, README requirement, source assertion, CI literal,
Python and WASM metadata carrier, workflow preflight, and release regression
moved in lockstep. Every shared dependency is pinned to published 0.11.0.

The release notes describe the complete M22 outcome and the immutable partial
v0.13.0 attempt accurately. The registry-only proof packages normalized local
stable crates, then compiles `rdocx` while all shared crates, including
`oxml-opc`, resolve from the published 0.11.0 family. The local patched
workspace graph cannot mask this dependency boundary again. Python, WASM, npm,
and PyPI remain outside publication authority.

**Depends on**: F-238, F-239, F-X077, F-X081.
**Test gate**: release, passed. All seven stable registry entries resolve at 0.13.1
against shared 0.11.0 under the authenticated owner. The annotated tag targets
the reviewed SHA, the GitHub release body is byte-identical to reviewed notes,
selected-family exclusions hold, and every applicable contribution
notification verifies. The contribution inventory is empty, so no notification
was required.

### F-X083, Close confirmed Issue 67 and intake Issue 69 (S)

Record `@emptinessform`'s v0.12.0 confirmation that F-X075 fixed Issue 67,
close that issue without reopening completed implementation, and preserve the
three independent Issue 69 mechanisms, measurements, proposed commits, and
authorship as inputs to F-X084 through F-X086. The intake compares each offered
fork commit with current main rather than treating external code as trusted.

**Depends on**: F-X075, F-X076.
**Test gate**: regression. The existing page-spanning restart regression passes,
the Issue 67 closure cites the reporter's confirmation, and each live Issue 69
mechanism maps to exactly one pending story with authenticated credit.

### F-X084, Narrow note-part paragraph cache invalidation (M)

Changing a footnote or endnote part must keep paragraph-cache reads enabled for
ordinary body paragraphs and conservatively rebuild only entries whose
paragraph carries a note reference. Restart, header, footer, and note-page
caches keep their full-context safety gates. Review the independently offered
`@emptinessform` commit `4777a741` against current main and retain contributor
credit for any adopted implementation.

**Depends on**: F-X072, F-X083.
**Test gate**: regression. Warm and fresh layout stay element-for-element equal
after note text, insertion, and deletion changes, at least 698 of 700 unaffected
paragraphs hit the cache, and deterministic output hashes remain unchanged.

### F-X085, Memoize restart body identities once per layout (M)

One lazy tri-state candidate-identity memo supplies unchanged-body,
first-change, common-suffix, and restart-record publication work so each body
block serializes its exact identity at most once per layout. Fingerprint misses
remain serialization-free, exact identity bytes remain authoritative after a
fingerprint match, and publication moves computed bytes into retained entries.
Test-only counters measure the bounded transient slot and byte-capacity peaks.
Review `@emptinessform` commit `eff0ea0c` independently and retain contributor
credit for any adopted implementation.

**Depends on**: F-X075, F-X083.
**Test gate**: regression. A 715-block edit computes at most 715 candidate
identities, warm and fresh layouts remain equal, the cache stays bounded, and
the deterministic corpus hashes do not move.

### F-X086, Provenance-safe restart after body-length changes (L)

Allow sourced insert, delete, Enter, merge, and selection-delete edits to reuse
the unchanged prefix restart checkpoint even when body block count changes.
The complete restart-record context gate remains exact, while whole-body
unchanged detection remains length aware. Tail reuse requires absent provenance
or equal body length, so shifted source indices cannot leave retained
`SourceSpan` paths stale. The implementation adopts the complementary mechanism
from independently offered `@emptinessform` commits `9e48bc86` and `c8315b92`
as the enabling and provenance-safety inputs respectively, with authenticated
contributor credit retained.

**Depends on**: F-X075, F-X083.
**Test gate**: regression. A sourced insert and delete near block 640 of 700
recomputes at most three pages, matches a fresh layout element for element with
equal source paths, keeps only contiguous prefix page identity, and fails if the
full-pagination veto is restored or stale tail provenance is reused. Enter,
adjacent merge, and multi-block selection deletion carry the same bounded and
exact sourced contract.

### F-X087, Portable authored Word charts from PR 71 (L)

Integrate Kevin Brown's PR 71 contribution as a hardened S71 scope exception.
Authored Word charts remain editable across Microsoft Word and Apple Pages
without image flattening. Typed axis titles, explicit visible axes, value-axis
number formats, generic RGB palettes, category-point colours, pie and doughnut
legends, percentage labels, explicit doughnut holes, and optional numeric-cache
format omission serialize in schema order. A chart gains a
relationship-owned Office theme only when no valid theme exists. A related
theme is valid only when its target exists, has the theme content type, and
parses as a DrawingML theme.

The Word mutation stages the complete `Document`, typed theme state, package,
and deterministic identifier owner before one commit. `RgbColor` is re-exported
through `oxml-chart`, `rdocx`, and `rpptx`. Preserve Kevin Brown's contribution
credit and do not import the PR's stale S65 ledgers or its now-occupied F-X077
identity.

**Depends on**: F-158, F-245, F-249.
**Test gate**: differential. At the reviewed S71 implementation SHA,
source-built line, bar, pie, and doughnut documents save and reopen with exact
chart and editable-workbook semantics. The candidate has SHA-256
`54faeec0d56767577afa014564d56571c46d00df11c73baaa38889999a39b3f9`.
Microsoft Word 16.112.3 build
16.112.26083020 opens the exact candidate without repair. Pages Creator Studio
15.1.1 build 7044.0.273 renders the authored axes, colours, legend, percentages,
and doughnut shape, then exports a DOCX whose chart and workbook data remain
exact across all four editable workbooks. Each run records the export digest,
while the gate compares parsed semantics because Pages recalculates manual
chart layout coordinates and drawing extents between exports.
Malformed correctly typed themes fail or are replaced on a staged candidate
without changing retained source bytes. The hash harness remains unchanged at
49 of 49.

### F-X088, Verify and close Issue 69 after S70 fixes (S)

Verify the live Issue 69 report against the three completed S70 fixes and close
the issue only after their combined evidence passes on the reviewed S71 SHA.
F-X084 owns note-reference-aware paragraph cache invalidation. F-X085 owns the
once-per-layout restart identity memo. F-X086 owns provenance-safe restart for
insert, delete, Enter, merge, and selection-delete body-length changes. Preserve
`@emptinessform`'s report and offered commits
`4777a74167495a5116289e1f905dfd9ad4dbe807`,
`eff0ea0c28b5eaf08180b09b58e0c0f486b7433b`,
`9e48bc86876c294b8daa314e577e84b6fcd7ac97`, and
`c8315b92857c951146fc866cd044b214194a09a8` in the next stable release
contribution inventory.

The closure evidence credits the reporter, links the six focused regressions,
states that v0.13.1 remains affected, and says the fixes will ship in the next
stable release without promising a date. The reporter fork contains no
committed timing harness. The qualified temporary reconstruction uses exact
v0.13.1 and S71 source archives, release mode, deterministic bundled fonts, the
reported 700 four-line paragraph and 3 by 3 table workload, a 63-page prime,
three positions, warmup, and alternating measured rounds. It reports min and
median times plus paragraph-cache and page-layout work, and distinguishes direct
engine model mutation on macOS from the reporter's Windows editor environment.

**Depends on**: F-X084, F-X085, F-X086.
**Test gate**: regression, passed at reviewed S71 SHA
`667416b1b54968b1524d57232c44f73a175fd27a`. All six focused
deterministic-font regressions passed, the complete workspace gate passed, and
the 49-entry hash harness remained unchanged. F-X084 through F-X086 are present
on S71 and absent from v0.13.1. In the 21-sample-per-operation timing
comparison, all S71 medians are at most 22.269 milliseconds. Footnote insertion
falls from a 48.157 millisecond v0.13.1 median to 14.688 milliseconds on S71,
and footnote deletion falls from 52.845 to 22.269 milliseconds. Both note edits
change from zero paragraph-cache hits and 700 builds to 699 hits and one build.
The authenticated evidence credits `@emptinessform`, preserves all four offered
commits, records the environment caveats, and states that the fixes will be in
the next stable release without a date. Issue 69 is closed as completed at
<https://github.com/tensorbee/rdocx/issues/69#issuecomment-5592205748>.

### F-X089, Capability-led README family (L)

The root README is the product front page and every crate-local README uses the
same outcome-first treatment. The root page leads with the complete native
document workflow, a seven-row implemented-outcome summary, working examples,
and a dated, evidence-backed comparison with relevant Rust and cross-language
alternatives. Exact property boundaries remain available through the canonical
capability matrix without leading with internal delivery classifications or
sprint state.

Each of the 26 crate-local documents explains the result its consumer can
achieve, at least three implemented capabilities, when to choose it, its place
in the workspace, and one checked example in the consumer's language or command
surface. Deprecated shims and unpublished support crates remain labelled
accurately, but status warnings do not replace the value proposition. Claims
come from current public APIs, package metadata, compiled examples, and
reviewed official comparison sources. Volatile popularity, price, size,
memory, and speed claims remain excluded unless a dated reproducible
measurement is checked into the repository.

**Depends on**: F-242, F-X009.
**Test gate**: regression. `python3 scripts/readme_doctests.py` compiles all 23
Rust examples across the 21 Rust-library READMEs, validates the CLI, Python, and
JavaScript snippets, checks versions and local links for all 27 package
documents, verifies the capability-led section contract, resolves the approved
official comparison sources in focused network mode, rejects extra rows,
duplicate evidence, or a broadened uniqueness conclusion, binds security claims
to default-off Cargo features, and proves every one of the 22 publishable
archives contains its byte-identical declared README.

### F-X090, Accept part-local producer drawing identities (S)

Producer documents open when the same normalized `wp:docPr/@id` appears in
different physical XML parts. Imported drawing identities are validated within
each part, then their complete union remains occupied input to the
package-global authored allocator. Producer XML remains unchanged, and
normalized duplicates inside one part remain invalid.

**Depends on**: F-255.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/72>.
**Test gate**: regression. `cross_part_producer_drawing_ids_do_not_block_document_open`
opens a source-built package whose body and header reuse one valid drawing id,
preserves both parts through mutation and reopen, allocates a new authored id
outside the occupied union, and still rejects same-part normalized duplicates.

### F-X091, Serialize unused root default namespaces safely (M)

Classify a producer root default namespace by namespace-aware use rather than
rejecting every unknown default binding. An unused declaration does not block a
typed mutation or save. A used, ambiguous, or malformed binding still fails
closed and leaves the package unchanged. Add fallible
`Document::try_replace_text` for the CLI while retaining the legacy infallible
signature. Nested declarations shadow the root by lexical scope, unprefixed
attributes do not consume the default, and successful serialization refreshes
the cached namespace facts from the published main-story bytes.

**Depends on**: F-255.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/73>.
**Test gate**: regression. `unused_root_default_namespace_allows_atomic_save`
mutates and reopens the reported package shape while retaining its prefixed raw
producer element. Scope regressions cover same-URI and different-URI shadows,
undeclaration, unprefixed attributes, malformed input, and duplicate defaults.
A used inherited default namespace still fails atomically through native and
CLI paths without a panic or partial output.

### F-X092, Preserve logical reading order in generated PDFs (L)

Make the shared PDF backend expose complete logical lines instead of
run-fragmented extraction for large Word documents and PowerPoint
presentations. Emit rich runs with run-wide extraction geometry and preserve
logical source order across adjacent styled and bidirectional runs without
changing glyph paint order, pagination, or raster geometry.
The PDF-local line planner coalesces only adjacent runs with matching semantic
ownership and baseline plus contiguous source spans or logical indices. One
initial text matrix and relative glyph placement preserve exact paint, while
the first run carries the complete logical line and later runs suppress
duplicate extraction. Nested group transforms retain the same final page
coordinates.

**Depends on**: F-255.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/74>.
**Test gate**: regression. `large_word_and_presentation_pdfs_preserve_logical_reading_order`
builds large DOCX and PPTX inputs with uniquely numbered multiword lines split
across runs. Pinned Poppler 26.01.0 extracts each substantial line once and in
logical order while deterministic raster output remains unchanged.

### F-X093, Preserve drawings through document comparison staging (M)

Keep package-authoritative main-story XML and namespace ownership through
comparison, tracked-body construction, staged reopen, and accept or reject
postconditions. Valid body and related-story drawings remain complete while
text revisions are emitted. Invalid drawings still fail atomically.

**Depends on**: F-255.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/75>.
**Test gate**: regression. `document_compare_preserves_inline_drawings_through_staging`
compares source-built packages containing body and header drawings whose text
sibling changes. It preserves exact inline and anchored wrappers, namespace
bindings, extended `docPr` children, relationships, and media through compare,
save, reopen, accept, and reject at run, word, and character granularity. A
stable multi-unit run appears once, while a genuinely missing `wp:docPr/@id`
still rejects atomically.

### F-X094a, Expose Word collaboration and redline commands in rdocx-cli (M)

Expose shipped comment, revision-resolution, and comparison facades through
nested `rdocx comment`, `rdocx revision`, `rdocx compare`, and
`rdocx toc rebuild` commands. Comment additions use zero-based half-open body
paragraph and run coordinates. Revision filters select at most one id, exact
author, or paired inclusive RFC 3339 date range. Every mutation requires an
explicit output, publishes atomically, and returns exact schema-1 JSON when
requested. Revision inspection remains explicitly scoped to the main story,
while resolution and comparison declare their all-supported-story scope.

**Depends on**: F-148, F-150, F-234, F-235.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/76>.
**Test gate**: integration. `cli_collaboration_commands_are_schema_stable_and_atomic`
lists and mutates comment threads, lists and resolves revisions, creates a
reopenable redline, verifies exact JSON, and proves invalid inputs publish no
destination.

### F-X094b, Structured CLI text and layout plus guarded replacement (L)

Add schema-1 JSON for rich accepted-view body text and deterministic body-item
layout. Text records carry a top-level body index and typed nested path. Layout
uses real point-space fragments for page-spanning items, empty tables, and
image-bearing paragraphs. `replace --expect N` guards the existing run-aware
replacement before publication.

The native sidecar keeps every direct body item addressable. Its public fragment
record exposes one-based physical and displayed pages plus point-space bounds,
while preserved unlaid items have an empty fragment list. Cached pagination
retains the same fragment result as fresh pagination without changing shared
positioned output.

**Depends on**: F-X032, F-X037, F-X047.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/76>.
**Test gate**: integration. `cli_structured_text_layout_and_guarded_replace_preserve_exact_contracts`
checks nested text paths, run formatting, multi-page body fragments, empty and
image extents, and an exact-count mismatch that creates no output.

### F-X094c, Priority rdocx Python collaboration, comparison, layout, and TOC (L)

The Python `Document` exposes current comparison, main-body comments,
deterministic layout and page lookup, and TOC rebuild through precisely typed
immutable snapshots. Structural mutations advance binding revision once only
after success. Comparison, layout, TOC rebuild, and serialization release the
GIL. The surface does not complete the future all-story work in F-291, F-293,
F-295, or F-310.

**Depends on**: F-X094b, F-148, F-232, F-234, F-235.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/76>.
**Test gate**: binding. `priority_word_operations_return_typed_snapshots_and_remain_atomic`
reopens a redline and comment thread, checks real layout fragments and TOC
counts, passes installed typing and stub checks, and proves native failures do
not mutate the Python document.

### F-X094d, rdocx Python sections, styles, rich stories, and hyperlinks (L)

After F-252, expose ordered section, style, rich header and footer, and
relationship-resolved hyperlink snapshots. Records retain source order, story
ownership, inheritance, and nested paths without adding a second document tree
or an untyped dictionary layer. Frozen Python records expose sections in EMU,
styles, physical stories, story items, all effective header and footer
variants, and hyperlinks. Native `StoryItemRef::links` returns existing
`LinkInfo` records and resolves each relationship through the checked story
owner. Native `Document::story_links` pairs the existing location and link
types in physical source order across nested and ancestor-owned items.

**Depends on**: F-252, F-255, F-X094c.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/76>.
**Test gate**: binding. `word_structure_snapshots_preserve_order_ownership_and_types`
opens a three-section document with inherited and independent rich variants,
styles, and links, then verifies exact frozen records and installed typing
through save and reopen.

### F-X094e, rpptx Python rendering, comments, and notes (L)

Expose deterministic slide and speaker-note PDF and PNG rendering, notes text,
and the current modern comment-author, thread, reply, and ordered mutation
facade through precisely typed Python values. Rendering releases the GIL and
collaboration mutation retains native identity and atomicity. The native
facade adds one-slide and all-slide deterministic PNG conveniences over the
same resolved layout path. Python returns frozen `CommentAuthor`, `Comment`,
and `CommentReply` values, accepts native GUID and RFC 3339 strings, and
advances its global revision only after a successful collaboration operation.

**Depends on**: F-136, F-217, F-226.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/76>.
**Test gate**: binding. `presentation_render_comments_and_notes_match_native_snapshots`
renders slide and notes outputs, reads notes text, mutates and reopens one
comment thread, passes installed typing, and proves invalid identities publish
no mutation.

### F-X094f, Prepare the version-aligned Python release paths (M)

Extend the reviewed release ceremony with independent Python distributions.
`py-rdocx-v0.13.2` selects `rdocx` at the matching stable source version, while
`py-rpptx-v0.11.0` selects `rpptx` at the matching incubating crate version.
Each release contains exactly six cp39-abi3 wheels and one source distribution,
uses trusted PyPI publication, publishes byte-identical GitHub release notes,
verifies registry ownership, and retains contribution evidence. Each project
uses its crate-local README as the Markdown long description and supplies a
specific summary, author, keywords, classifiers, and project URLs. The
artifact gate verifies that metadata and required installation, quick-start,
typing, and project-link guidance in both archive formats. The immutable PyPI
`rdocx 0.13.1` release remains available, so the corrected metadata ships as
0.13.2. A manual
`wheels.yml` run at the reviewed SHA is build-only and supplies the exact
artifacts for clean Python 3.9 and 3.12 install and runtime checks. Strict
typing and stub checks run under Python 3.12. After separate exact-tag
approvals, S72 published and verified `rdocx 0.13.2` and `rpptx 0.11.0` from
reviewed SHA `2b009243ed39ab66470d7484d490985368e865a8`. Both GitHub release
bodies match their reviewed notes byte for byte. The completed release gate
notified and closed Issues 72 through 76, contributor PRs 77 through 80, and
the unmerged verification PR 82.

**Depends on**: F-137, F-138, F-X094a, F-X094c, F-X094d, F-X094e, F-X096.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/76>.
**Test gate**: release preparation.
`python_release_contract_rejects_partial_or_unapproved_publication` accepts
only the exact selected tag, distribution, six wheels, one source archive,
matching native crate version, trusted publisher, reviewed-note, verification,
and approval contract. Negative mutations reject every mixed, mismatched,
partial, or manual-publication path.
`python_release_contract_requires_complete_project_metadata` requires the
reviewed long description and project metadata in each source project and
built archive.

### F-X095, Integrate PRs 77 through 80 and restore deterministic CI (L)

Integrate the contributor outcomes from PRs 77 through 80 at pinned heads
`aed8f14d826e43fee52b6da75c47fe2c5d37645a`,
`4b8fd0d15b3920abf3e40f46f7752ade23589bf5`,
`8ede12b4102fb8bdc9421c22e059b7df010e2113`, and
`9a9d3e8eeab2a5b8f2088930beae50ebce918f23`. Preserve contributor credit while
reconciling the changes against the completed S72 section, story, binding, and
release work. Numbering reports only retained extra XML and attributes as
unmodelled. Document, self-closing body, revision, marker, field, table-cell,
and TOC reader facts remain namespace-aware, bounded, schema-ordered, and
stable through save, reopen, and repeated save. Pedro Assumpcao is credited for
the four pinned contributor heads in the sprint delivery record and release
notes.

Restore hosted Presentation fidelity by installing the exact reviewed
LibreOffice 26.2.5.2 and Poppler 26.01.0 builds on Ubuntu 24.04. Package-manager
LibreOffice is not an accepted substitute. Retain the existing S72 Python
binding repair for documents that carry an authored font table and prove both
reported hosted failures are absent on the integrated branch.

**Depends on**: F-X071, F-253.
**GitHub pull requests**: <https://github.com/tensorbee/rdocx/pull/77>,
<https://github.com/tensorbee/rdocx/pull/78>,
<https://github.com/tensorbee/rdocx/pull/79>, and
<https://github.com/tensorbee/rdocx/pull/80>.
**Test gate**: regression. The focused contributor reader tests cover narrowed
numbering evidence, strict body boundaries, missing revision authors, marker
child content, complex-field properties, cell margins, empty cells, nested
tables, and self-closing TOC coordinates. The CI contract test rejects a moving
LibreOffice installation or a non-Ubuntu Presentation fidelity runner. The
complete `rdocx-oxml`, `rdocx`, Python binding, workflow regression, and hash
harness gates must pass. Exactly seven `word/document.xml` hashes may change
for self-closing empty paragraphs, while every PNG and PDF fingerprint remains
unchanged.

### F-X096, Align Python distribution versions and release tags (M)

Publish each Python distribution at the version of its corresponding native
crate. The corrective stable source, native `rdocx`, `rdocx-py`, and the next
PyPI `rdocx` release use 0.13.2. The immutable PyPI `rdocx 0.13.1` release and
the complete crates.io 0.13.1 family remain available.
`rpptx-py` and PyPI `rpptx` use 0.11.0 with native `rpptx`, rather than
inheriting the unrelated stable workspace version 0.13.2. Package metadata,
wheel and source archive names, installed module versions, PyPI records, and
GitHub releases must all agree.

Use `py-rdocx-vX.Y.Z` and `py-rpptx-vX.Y.Z` as the Python tag namespaces. The
existing `v*` stable Rust and `rpptx-v*` incubating Rust tag families remain
unchanged, so neither Python tag can start crates.io publication. A tag build
may build the complete matrix, but its trusted publish job selects exactly the
one matching distribution. Manual dispatch remains build-only.

**Depends on**: F-X094e.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/76>.
**Test gate**: release preparation.
`python_release_contract_keeps_distribution_versions_independent` proves exact
crate and project version agreement, disjoint tag routing, six wheels and one
source archive per selected distribution, manual build-only behavior, and
fail-closed rejection of a version or family mismatch.

### F-X097, Preserve namespace-scoped drawings and complex fields in comparison (M)

Document comparison retains namespace bindings inherited by inline and anchored
drawing wrappers, including declarations owned by a story-part root or the
outer `w:drawing`. Run ownership maps physical complex-field XML onto the
modeled runs used by comparison, so a text edit next to a field does not fail
because the source contains more physical `w:r` elements than modeled runs.
Malformed drawings still fail atomically.

**Depends on**: F-X093, F-234.
**GitHub issues**: <https://github.com/tensorbee/rdocx/issues/75> and
<https://github.com/tensorbee/rdocx/issues/85>.
**GitHub pull request**: <https://github.com/tensorbee/rdocx/pull/106>.
**Test gate**: regression.
`comparison_preserves_inherited_drawing_namespaces_and_complex_fields` compares
body and header drawings with declarations at each reported ancestor scope,
then compares a changed paragraph containing a complex field. Save, reopen,
accept, and reject retain relationships, drawing identity, field structure,
and changed text without a count mismatch or partial mutation.

### F-X098, Preserve content-control type payloads (M)

Retain the selected content-control type element's attributes, ordered children,
and local namespace bindings while exposing the existing typed discriminator.
An unchanged type writes its preserved payload under the fixed output prefix.
Changing the public discriminator replaces that payload with the canonical
empty element for the selected type, without disturbing other `w:sdtPr`
children.

**Depends on**: F-253.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/84>.
**Test gate**: round-trip.
`content_control_type_payload_round_trips_until_type_changes` preserves reported
checkbox, date, combo-box, repeating-section, citation, and equation attributes
and child payloads, then proves an explicit type mutation emits only the
canonical replacement in schema order.

### F-X099, Expose direct body ownership for story items (M)

Keep the existing recursive `StoryItem.index_path` contract and add an optional
direct main-body owner index for items that can safely seed `RunPosition` and
other direct-body APIs. Native and Python snapshots expose the same value.
Nested items identify their containing direct body child rather than their flat
scan ordinal, and items outside the main story report no body owner.

**Depends on**: F-253, F-X094d.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/86>.
**Test gate**: binding.
`story_items_expose_safe_direct_body_owners` verifies direct paragraphs and
tables, nested fields, drawings, and content controls map to the correct body
child through native and installed Python surfaces. Header and footer items
remain unanchored, and the legacy recursive path remains unchanged.

### F-X100, Preserve explicit false table toggles (S)

Parse `w:tblHeader`, `w:cantSplit`, and `w:noWrap` through the shared OOXML
on-off vocabulary rather than element presence. Preserve explicit false values
as false and serialize them canonically, while retaining the existing meaning
of absent and bare true elements. F-258 builds its authoring setters on this
lossless low-level representation.

**Depends on**: F-253.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/83>.
**GitHub pull request**: <https://github.com/tensorbee/rdocx/pull/101>.
**Test gate**: round-trip.
`explicit_false_table_toggles_remain_false` opens every accepted false lexical
form for row header, split policy, and cell wrapping, then saves and reopens
without converting any value to true.

### F-X101, Honor run-level page breaks during pagination (M)

Carry forced page-break identity from ordered run content through line breaking
into Word pagination. A page break in its own paragraph or between two pieces
of text ends the current physical page immediately. Line breaks keep their
current line-only behavior, and column breaks remain separately classified for
the existing single-column limitation rather than silently becoming page
breaks. `LayoutLine::forced_break_after` carries the non-exhaustive
`ForcedBreakKind`, and overflow pagination chooses the earlier of its ordinary
fit boundary and the next page break.

**Depends on**: F-260.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/88>.
**Test gate**: differential.
`run_level_page_breaks_match_word_pagination` constructs both reported page
break shapes, compares their page count and page text with the pinned Word
layout oracle, and proves PDF, PNG, page fields, and TOC page targets use the
same resulting pagination.

### F-X102, Resolve header and footer pictures in their story scope (M)

Lay out inline and anchored header and footer drawings against the relationship
scope of the physical story part that owns them. Body, header, and footer
relationship identifiers may collide without sharing media. Missing or
external story relationships produce one stable diagnostic and never fall
back to a document-level image with the same identifier.

The layout input keys related images by selecting main-part relationship and
story-local relationship. Each header or footer lowers its paragraphs through
a scoped `MediaRegistry` view that shares the immutable media payload map.
Footer loading follows the same internal-target rules as header loading, and
ordinary drawing diagnostics are deduplicated by scoped relationship.

**Depends on**: F-255.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/89>.
**Test gate**: differential.
`header_and_footer_pictures_render_from_story_relationships` builds body,
header, and footer pictures with colliding local relationship identifiers,
then compares deterministic PNG and PDF output with the pinned LibreOffice
render and verifies the expected image objects and alternate text.
The deterministic sample baseline changes only for the feature-showcase PDF.
The existing 400 by 40 header logo is now present on page 11.

### F-X103, Accept standard TOC switches and report rebuild diagnostics (M)

Accept Word's argument-free `TOC \\z` switch as a retained display policy that
does not block rebuilding in paginated output. Keep the switch in the field
instruction. Return the ordered diagnostic messages produced by a TOC rebuild
through native and Python reports, with `diagnostic_count` derived from the
same collection rather than maintained separately.

**Depends on**: F-X098.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/90>.
**GitHub pull request**: <https://github.com/tensorbee/rdocx/pull/101>.
**Test gate**: binding.
`word_default_toc_switch_rebuilds_and_reports_ordered_diagnostics` rebuilds the
reported Word-default instruction, preserves its content-control payload,
exposes no diagnostic, and returns exact ordered messages for malformed and
unsupported controls through Rust, Python, typing, and save-reopen checks.
The native report owns `Vec<String>` diagnostics and derives its compatibility
count through an accessor. Python exposes the same messages as a tuple and
derives its count from that tuple-backed snapshot.

### F-X104, Render DrawingML picture transparency (M)

Model the bounded `a:alphaModFix` child of an embedded picture blip as a
validated zero-to-100000 amount while preserving unsupported sibling effects
and duplicate or foreign lookalikes in order. Namespace resolution accepts the
conventional prefix and aliases declared through the enclosing picture fill.
Propagate its effective opacity through slide, layout, master,
background, cached preview, SVG, PDF, and raster rendering without changing
opaque pictures or animation opacity.

**Depends on**: F-217.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/91>.
**Test gate**: differential.
`picture_alpha_mod_fix_matches_presentation_renderers` compares slide and
layout pictures at 30 percent opacity plus an opaque control against the pinned
LibreOffice raster, then checks round-trip XML, SVG group opacity, PDF alpha,
and repeated deterministic PNG output.

### F-X105, Separate slide-owned placeholders from master header flags (M)

Treat an occupied date, footer, or slide-number placeholder physically present
on a slide as slide content. Master and layout `p:hf` flags govern only latent
placeholders inherited from that same source part. An inherited layout or
master placeholder still requires its own enabling container and is suppressed
by an occupied slide placeholder of the same latent type. The pinned secondary
oracle records the decision while native PowerPoint confirmation remains
optional.

**Depends on**: F-226.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/92>.
**Test gate**: differential.
`slide_owned_latent_placeholders_ignore_master_header_flags` covers absent,
all-false, and slide-number-only master `p:hf` containers. Slide-owned numbers
remain, unoccupied inherited dates remain hidden, and deterministic Rust text
and raster visibility match LibreOffice 26.2.5.2 through Poppler 26.01.0.

### F-X106a, Expose indexed content mutation and counted replacement in Python (L)

Expose native direct-body paragraph insertion, content cloning and movement,
content-index lookup, counted run-aware literal replacement, and counted regex
replacement through the existing Python `Document` and content handles.
Inputs use existing body coordinates and live Paragraph or Table handles.
Popping returns an opaque reusable `ContentFragment` whose typed kind is its
only exposed content. Each successful structural mutation advances the binding
revision exactly once. Counted replacements advance it only for a nonzero
count, while a failed preflight leaves the document and all handles unchanged.

**Depends on**: F-254, F-X099.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/94>.
**GitHub pull requests**: <https://github.com/tensorbee/rdocx/pull/109>,
<https://github.com/tensorbee/rdocx/pull/111>.
**Test gate**: binding.
`python_indexed_content_mutation_is_counted_and_atomic` inserts, clones, moves,
locates, and replaces content split across runs, then verifies exact counts,
stale-handle behavior, typing, save-reopen output, and rollback on invalid
coordinates or replacement syntax.

### F-X106b, Expose paragraph and run formatting mutations in Python (M)

Expose paragraph style and numbering readers and setters, run `style_id`
readers and setters, and highlight read and write access through the existing
Python paragraph, run, and font handles. Highlight uses Word's named
`ST_HighlightColor` vocabulary in both directions, while run shading remains a
separate six-digit hexadecimal or `auto` property. Values use the established
typed enums and nullable property conventions. Setters preserve unrelated
ordered run content and do not advance the binding revision because formatting
mutation does not change structural identity.

**Depends on**: F-X106a.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/94>.
**GitHub pull request**: <https://github.com/tensorbee/rdocx/pull/108>.
**Test gate**: binding.
`python_paragraph_and_run_formatting_matches_native_facades` applies styles,
numbering, named highlights, and shading to mixed-content runs, checks
native-equivalent values after reopen, rejects invalid names without mutation,
and passes installed strict typing and stub checks.

### F-X106c, Expose story mutation, hyperlinks, revisions, fields, and XML in Python (L)

Expose story text replacement, default header and footer text, story-scoped
hyperlink creation, revision snapshots and the current accept and reject
filters, field-cache updates, and read-only story-item XML through typed Python
methods and frozen values. Reuse native staged operations and StoryId ownership.
Do not expose a mutable raw-XML injection path or create a second document
model. Cloning removes duplicate comment anchors, story replacement removes
only hyperlinks made empty by that replacement, StoryItem snapshots carry and
reject stale binding revisions, and content lookup returns direct paragraph
matches before enclosing controls while exposing every ambiguous coordinate.
The compatibility StoryItem constructor maps omitted or `None` XML to empty
immutable bytes.

**Depends on**: F-X103, F-X106b.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/94>.
**Test gate**: binding.
`python_story_revision_field_and_xml_operations_are_typed_and_atomic` mutates
body and related stories, creates a scoped link, resolves revisions through
every requested filter, updates field caches, reads exact item XML, and proves
runtime, typing, GIL, revision, clone-anchor, direct-match lookup, and
failure-atomicity contracts.

### F-X107, Clone and remove existing table rows (M)

Add native and Python table operations that clone an existing row before or
after a requested position and remove a row by index. Cloning retains row
properties, cell properties, nested content, and preserved XML while assigning
fresh identities where the package-wide identifier contract requires them.
The native document methods return the inserted boundary and removal result.
Python Table methods accept negative source indexes, insert after the source by
default, and stale structural handles once after success. Row header and split
setters accept true, false, and removal using F-X100's lossless toggle
representation. Root namespace attribute names are converted to the prefix
vocabulary expected by content fragments, so an unused default namespace never
becomes an illegal `xmlns:xmlns` declaration. Removing a vertical-merge restart
promotes the matching continuation below. Every invalid index, topology, XML,
or reopen result fails without mutation.

**Depends on**: F-258, F-X106a.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/95>.
**Test gate**: binding.
`table_rows_clone_remove_and_clear_through_native_and_python` clones a formatted
nested row, clears both row toggles, removes the source row, and verifies
schema order, identities, rendering, a Word-style root default namespace,
installed typing, and save-reopen output.

### F-X108, Replace an existing picture atomically (M)

`Document::replace_image` and `replace_image_for_story` replace image bytes
through an existing body or story-local relationship while preserving the
relationship identifier and drawing markup. A format change
allocates a correctly named media part, updates the selected relationship and
content types, and removes the old part only when it is no longer referenced.
Shared targets use copy-on-write behavior so replacing one occurrence does not
silently change another. Python exposes matching operations over `Story`
snapshots. Native and Python operations publish only a fully validated package
candidate.

**Depends on**: F-255, F-X106c.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/96>.
**Test gate**: binding.
`replace_image_preserves_drawings_and_story_relationship_ownership` replaces
shared and unshared body, header, and footer images across PNG and JPEG,
verifies copy-on-write targets and content types, and proves Rust and Python
failure atomicity through save and reopen.

### F-X109, Split text runs at Unicode character offsets (M)

Add a checked native and Python `split_run` primitive for direct-body
paragraphs. The offset is a Unicode scalar-value index in the run's visible
literal text, and zero or end offsets are defined no-op boundaries. A split
copies run properties, treats tabs, breaks, fields, drawings, references,
symbols, and raw children as zero-width, keeps them in original order, updates
hyperlink and marker spans, and returns the selected or new run boundary so
existing half-open `RunRange` comment APIs can anchor exact words without
changing the stable `RunPosition` struct.

**Depends on**: F-260, F-X106a.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/97>.
**Test gate**: binding.
`split_run_enables_exact_comment_ranges_without_losing_content` splits ASCII,
multibyte, hyperlink, field-adjacent, and mixed-content runs, anchors a comment
to the selected words, and verifies accepted text, formatting, marker ranges,
typing, rollback, and save-reopen order.

### F-X110, Control field updates on document open (S)

Model `w:updateFields` in settings with the shared Word on-off vocabulary and
preserve its schema slot. Native and Python accessors return `None` when the
element is absent or unmodelled and accept `None`, true, or false to remove or
set one modeled occurrence through the existing staged settings mutation
boundary. Duplicate and malformed forms remain byte-preserved and reject
ambiguous mutation. No field update operation changes this policy implicitly.

**Depends on**: F-244, F-X100.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/98>.
**Test gate**: binding.
`update_fields_on_open_is_typed_optional_and_schema_ordered` covers absent,
bare true, explicit false, namespace aliases, duplicate preservation,
set-clear-reopen behavior, Python typing, and rollback on relationship
allocation failure.

### F-X111, Attach portable CLI binaries to Rust releases (L)

Build `rdocx` for stable tags and `rpptx` for incubating tags on the six
reviewed Linux, macOS, and Windows targets. Package one executable, its crate
README, and the workspace licence per target-specific archive. The aggregate
job rejects missing, extra, empty, non-executable, or byte-mismatched members
and produces the complete SHA-256 checksum manifest. Asset validation completes
before crates.io publication can start, and the GitHub release waits for both.
Exact `cargo-binstall` metadata resolves the same selected-family archives.
The static musl binary disables system font discovery while retaining bundled
fonts. Python releases remain unchanged and carry no CLI assets.

**Depends on**: F-X095.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/100>.
**Test gate**: release preparation.
`rust_release_assets_are_complete_family_scoped_and_installable` mutation-tests
tag routing, runner and target coverage, archive names and contents, checksums,
failure propagation, release upload ordering, and `cargo binstall` resolution
for both CLI crates.

### F-X112, Publish the complete S73 package families (L)

Publish the next reviewed minor version for the stable rdocx family and its
matching PyPI `rdocx` distribution, plus the next reviewed minor version for
the incubating rpptx and shared family and its matching PyPI `rpptx`
distribution. Run four separate `/release` actions at one clean reviewed S73
SHA. Each action retains its existing exact family allowlist, requires a fresh
immediate approval, verifies registry ownership and artifacts, and posts a
human release result to every included issue and pull request. The stable Rust
release supersedes rather than backfills the unpublished 0.13.2 crate set.
The approved versions are stable Rust and PyPI `rdocx` 0.14.0 and incubating
Rust and PyPI `rpptx` 0.12.1, under tags `rpptx-v0.12.1`, `v0.14.0`,
`py-rdocx-v0.14.0`, and `py-rpptx-v0.12.1`. The failed immutable
`rpptx-v0.12.0` tag published no packages and created no GitHub release. The
recovery incubating tag publishes first because packaged stable crates require
the shared 0.12.1 registry family.

**Depends on**: F-257 through F-263, F-X097 through F-X111, F-X113 through F-X122.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/99>.
**Test gate**: release preparation.
`s73_release_contract_requires_four_version_aligned_families` proves exact
Rust and Python version agreement, the 7-package stable and 15-package
incubating allowlists, the four reviewed tags, and reviewed notes whose
linked issues, pull requests, and credited contributors equal the per-family
inventory required by the stories each family ships. The seven-file Python
artifact sets, selected-family CLI release assets, separate tag approvals,
registry owners, and posted notifications are proved by `/release`.
After comment verification, close each included issue or pull request that
remains open and is fully addressed by the published outcome. Leave already
closed records unchanged.

### F-X113, Preserve appended paragraphs in document comparison (M)

Correct terminal paragraph-mark ownership when comparison inserts two or more
paragraphs after the original final paragraph. Rejecting the staged revisions
must reproduce the original without an extra empty paragraph, and accepting
must reproduce the edited story. Start and middle insertions, intentional empty
paragraphs, fields, drawings, and unrelated package parts retain their current
behavior. A self-closing original final paragraph expands around the tracked
boundary instead of emitting paragraph properties as raw body content.

**Depends on**: F-X097.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/115>.
**Test gate**: regression.
`comparison_appends_multiple_terminal_paragraphs_without_residue` compares one,
two, and three appended paragraphs and proves exact accept and reject
reconstruction with no synthetic terminal content.

### F-X114, Rebuild TOC entries with document styles and geometry (M)

Resolve built-in TOC levels by `w:name="toc N"` so localized style ids remain
authoritative. Use an effective style right tab when present and otherwise
derive the page-number stop from the field's section text width. Numbering tab
suffixes become ordered `w:tab` run content rather than literal control
characters inside `w:t`.

**Depends on**: F-X103, F-263.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/116>.
**Test gate**: regression.
`rebuilt_toc_uses_localized_styles_section_tabs_and_structural_suffixes` covers
localized ids, effective style tabs, A4 margins, invalid geometry fallback,
unmodelled style-child preservation, and numbered headings through save,
reopen, layout, and pinned Word 16.113 comparison.

### F-X115, Preserve modern comment metadata and identity (M)

Use the standard Open XML commentsExtended content type, keep comment ids and
parent links stable through rdocx save and reopen, and add optional validated
RFC 3339 dates through native `add_comment_with_date` and
`reply_to_with_date` and the Python `date` keyword. New ids use the unused
nonnegative space. No date remains the deterministic default, and docs state
that third-party editors may independently renumber comments.

**Depends on**: F-X109.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/117>.
**Test gate**: regression.
`comments_keep_standard_content_type_ids_dates_and_threads` proves content
type, ids, dates, parents, replies, resolved state, Python typing, and no-op
sidecar preservation through reopen.

### F-X116, Make Python story reads linear and complete (L)

Materialize one story source and owner inventory per Python snapshot rather
than rebuilding the package for every item. Use the same accepted-view walker
for StoryItem text, Paragraph text, and Paragraph runs. Visible runs nested in
tracked insertions and inline content controls retain recursive source paths,
support checked mutation, and become stale after structural edits.

**Depends on**: F-X106c, F-X109.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/118>.
**Test gate**: performance.
`python_story_inventory_scales_linearly` counts complete-story traversals while
doubling paragraphs, table cells, and hyperlinks, and the companion binding
gate proves nested visible runs agree across every text view. Story-item and
hyperlink snapshots each build their source inventory once, and path-backed
nested run mutation is checked through save, reopen, and stale-handle failure.

### F-X117, Render transparent and large raster pictures safely (M)

Premultiply decoded RGBA before constructing tiny-skia pixmaps. Raise the
checked decoded-image ceiling to 64 MiB for the reported 4000 by 1500 and 2100
by 2100 assets while retaining the 16 MiB encoded ceiling and checked dimension
and allocation bounds. Supported images render in PDF and every raster format.
An image beyond the bound records its scoped rejection, reports one stable
diagnostic, and lowers as a visible bounds fallback instead of disappearing.

**Depends on**: F-X104.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/119>.
**Test gate**: raster.
`straight_alpha_images_composite_with_premultiplied_pixels` proves transparent
stored white and black pixels compose identically, while the large-image gate
covers both reported successful sizes and one explicit over-limit failure.

### F-X118, Make notes rendering and replacement safe (L)

Render a notes slide from its already known owning slide when the producer
omits the reverse relationship, while rejecting conflicting owners. Add staged
formatting-preserving notes text mutation and include notes in presentation
replacement counts. The CLI shares the guarded output policy, adds `--expect`,
rejects zero unexpected matches, and publishes only after validation.

**Depends on**: F-X105, F-X111.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/120>.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/121>.
**Test gate**: CLI.
`rpptx_replace_is_guarded_counted_and_includes_notes` covers existing outputs,
input equality, zero and expected counts, speaker notes, formatting, rollback,
and staged-file cleanup. The companion
`notes_render_without_a_reverse_slide_relationship` regression covers
Google-style notes relationship graphs and rejects conflicting owners.

### F-X119, Complete round-three Python authoring and inspection (L)

The Python bindings accept in-memory Word picture insertion with checked
StoryItem placement and source-compatible path-aware comment positions for
table-cell paragraphs. Presentation handles expose shape bounds and identity,
run font name, size and color, text autofit mode, and a Run text setter that
preserves formatting. The existing direct-body RunPosition remains source
compatible.

**Depends on**: F-X106c, F-X108, F-X109, F-X115, F-X118.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/121>.
**Test gate**: binding.
`python_round_three_authoring_and_inspection_is_typed_and_lossless` exercises
every added Word and PowerPoint operation from installed wheels, then verifies
typing, relationships, properties, save-reopen behavior, and failure atomicity.

### F-X120, Accept fractional DOCX line spacing values (S)

Accept producer-written plain decimal `w:spacing/@w:line` values and normalize
them to the nearest signed integer twip, with exact half values rounded away
from zero. Preserve the existing integer path. Reject exponent notation,
non-finite values, malformed decimals, and values outside the signed 32-bit
range without weakening any other spacing attribute. Save the normalized value
canonically as an integer.

**Depends on**: none.
**GitHub pull request**: <https://github.com/tensorbee/rdocx/pull/122>.
**Test gate**: regression.
`word_fractional_line_spacing_opens_with_nearest_twip_values` covers observed
producer values, exact positive and negative halves, signed boundaries,
canonical save and reopen, invalid forms, and deterministic layout.

### F-X121, Adopt PR 123 authored line-chart portability (S)

Adopt Kevin Brown's PR 123 at exact head
`1375b6342548e79ec17faa99ac76a57e4a1c5e9b`. Authored axis titles declare an
empty layout followed by non-overlay semantics. Authored line plots explicitly
disable chart-level markers and smoothing so viewers do not invent per-point
markers or smooth the path. Other chart families retain their existing output,
and source data, editable workbooks, and palette choices remain unchanged.

**Depends on**: F-X087.
**GitHub pull request**: <https://github.com/tensorbee/rdocx/pull/123>.
**Test gate**: regression.
`authored_charts_emit_portable_viewer_defaults` proves title child order,
explicit false line defaults, non-line exclusion, parse and rewrite stability,
and unchanged workbook and palette semantics. The pinned external oracle binds
the resulting four-chart DOCX to
`ab67b50393fc5258f7a3e9719344639d665feccc2615b13cab1915ea9a84566b`.

### F-X122, Recover the immutable rpptx 0.12.0 release attempt (M)

Treat CRLF and LF as equivalent representations when the Rust release
workflow validates packaged README and licence text. Keep exact archive names,
member sets, executable checks, nonempty payload checks, archive checksums, and
text content after newline normalization. The failed immutable
`rpptx-v0.12.0` tag remains at its reviewed commit with no registry packages or
GitHub release. Prepare the complete 15-package incubating Rust family,
unpublished WASM and binding carriers, stable shared dependency pins, and PyPI
`rpptx` together at 0.12.1. F-X112 then publishes `rpptx-v0.12.1` before the
unchanged stable 0.14.0 family and finishes with `py-rpptx-v0.12.1`.

**Depends on**: F-X111, F-X119, F-X121.
**Test gate**: release regression.
`rpptx_0_12_1_recovery_is_version_aligned_and_line_ending_safe` proves exact
0.12.1 version carriers and dependency pins, the revised four-tag S73 contract,
CRLF acceptance for packaged text, and rejection of changed text or weakened
archive validation.

### F-X123, Accept producer TOC style variants (S)

Rebuild TOC fields whose custom-style list ends in one producer-added comma.
Resolve duplicate style identifiers deterministically for TOC discovery without
weakening the strict public style-graph validator used by style mutations.
Report each duplicate choice while retaining the package's complete style XML.

**Depends on**: F-X114.
**GitHub issues**: <https://github.com/tensorbee/rdocx/issues/124> and
<https://github.com/tensorbee/rdocx/issues/125>.
**Test gate**: regression.
`toc_rebuild_accepts_trailing_style_separator_and_duplicate_style_ids` proves
both producer variants, deterministic first-definition lookup, diagnostics,
entry generation, save and reopen, and unchanged strict mutation validation.

### F-X124, Make content cloning linear and explicit (M)

Clone one direct body child with bounded linear package work rather than
repeated whole-story discovery and reopen cycles. Preserve transactional
identity freshening, relationship scope, and stale-handle behavior. Python
type errors name `source` and `destination` and state that the latter is a
direct body index. Source and destination resolve from one owned story
inventory, and direct-content scans reserve section-property inspection for
preserved nodes.

**Depends on**: F-X106a, F-X116.
**GitHub issues**: <https://github.com/tensorbee/rdocx/issues/126> and
<https://github.com/tensorbee/rdocx/issues/132>.
**Test gate**: regression.
`clone_content_scales_linearly_and_names_invalid_arguments` proves bounded
growth over source-built body sizes, unchanged cloned content and identities,
and exact Python errors for the two reversed-signature cases.

### F-X125, Compare table grid changes (M)

Represent a changed table grid as one tracked table deletion followed by one
tracked table insertion when a cell-level revision cannot reproduce both
grids. Acceptance yields the edited table and rejection yields the original,
while surrounding paragraphs and unchanged tables retain normal comparison.
The established row-marker representation removes the unused table shell
during revision resolution, so no new block wrapper grammar is introduced.

**Depends on**: F-X065, F-X097.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/127>.
**Test gate**: regression.
`comparison_tracks_changed_table_grids_as_table_replacement` covers gained,
lost, and resized columns, exact acceptance and rejection, revision inventory,
schema order, save and reopen, and unchanged row and cell comparison.

### F-X126, Preserve drawings through comparison acceptance (M)

Close required drawing bindings on the inline or anchor root in comparison-only
story projections while preserving the source ownership used by package
serialization. Text-only edits around unchanged body, header, and footer
drawings pass the acceptance and rejection postconditions without hiding a
real drawing change or changing story-local relationship ownership.

**Depends on**: F-X097, F-X102.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/128>.
**Test gate**: regression.
`text_only_comparison_with_body_header_and_footer_drawings_accepts_exactly`
uses source-built root-owned and run-owned namespace variants across run, word,
and character comparison. It proves exact acceptance and rejection, byte-exact
self-comparison, scoped relationships and media, normalized raw drawing
payload, complex-field survival, and changed-drawing sensitivity.

### F-X127, Collapse adjacent page break requests (S)

Treat a paragraph-level `pageBreakBefore` immediately after a run-level page
break as one page transition. Do not collapse either request across intervening
visible content, paragraph shading or borders, revision marks, drawing-clear
offsets, tables, section transitions, columns, or non-page breaks.

**Depends on**: F-X101.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/129>.
**Test gate**: differential.
`adjacent_run_and_paragraph_page_breaks_share_one_transition` proves two pages
for the combined case, unchanged single-break controls, separation boundaries,
and the pinned LibreOffice page and text result in deterministic font mode.

### F-X128, Preserve Word paragraph and revision identities (M)

Retain namespace-aware root attributes on modeled paragraphs, runs, and
section properties, including `w14:paraId`, `w14:textId`, and every `w:rsid*`
value. Serialize them in deterministic source order, preserve foreign and
unknown attributes, and keep authored identity allocation separate from this
lossless reader correction.

**Depends on**: F-X115.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/130>.
**Test gate**: round-trip.
`paragraph_run_and_section_identity_attributes_survive_noop_save` proves exact
modeled and foreign root attributes across save and reopen, aliases, edits,
public item filtering, schema order, and deterministic bytes. Focused unit
coverage rejects alias duplicates and pins authored `paraId` precedence.

### F-X129, Tolerate unmatched notes placeholders (S)

Ignore a notes-slide placeholder whose complete placeholder key has no notes
master match. Continue overlaying every matched placeholder and rendering
non-placeholder notes content. Keep ambiguous or multiply matched placeholders
as hard failures and return one ordered diagnostic for each skipped overlay.

**Depends on**: F-X118.
**GitHub issue**: <https://github.com/tensorbee/rdocx/issues/131>.
**Test gate**: differential.
`notes_pdf_skips_only_unmatched_slide_placeholder_overlays` source-builds the
Google Slides index variant and proves unchanged matched output, exact notes
text and geometry, and package-byte preservation. Its focused unit matrix
proves source-ordered diagnostics, ambiguity rejection, and the required
slide-image failure.

### F-X130, Show package depth, footprint, and speed (L)

Strengthen the root and all 26 crate-local READMEs after the S74 authoring
surface is complete. Each page must explain the depth that matters to its own
consumer, lead with concrete implemented outcomes, and connect specialist
crates to the complete Rust, CLI, Python, and browser families. The `rdocx-py`
and `rpptx-py` pages remain the long descriptions published on PyPI and must
make their native engine, typed API, local execution, rendering, review, and
package-preservation advantages immediately visible.

Add reproducible, dated evidence for package footprint and speed where the
measurement applies. Rust crate archive sizes, CLI release assets, Python wheel
and source archive sizes, installed footprint, large-document layout and PDF
throughput, and any Python boundary measurements must name the exact version,
platform, build mode, input, command, and statistic. Every uniqueness statement
must be bounded to a named, dated set of reviewed official sources. Do not make
an unqualified claim about every library, or compare timings produced by
different workloads or environments.

Extend the existing README validator and its mutation tests so capability,
comparison, size, and performance evidence cannot drift from the command that
produced it. All Rust examples still compile, Python and shell snippets still
match the installed surfaces, local links resolve, and every published crate,
wheel, source archive, and CLI bundle carries the intended README text.

**Depends on**: F-X089, F-264, F-265, F-266, F-267, F-268, F-269, F-270.
**Test gate**: regression.
`readme_depth_footprint_and_speed_claims_are_evidence_backed` proves the exact
27-page inventory, complete family and Python depth summaries, bounded official
comparisons, reproducible measurement provenance, checked examples, and
byte-identical packaged long descriptions.

**Tracked human action**: Python wheel and source-distribution sizes remain
absent until the six-platform `wheels.yml` job records them for the
`rdocx-py` and `rpptx-py` pages. The installed Python site-packages footprint
and Python boundary timing remain absent until each reviewed wheel is measured
with its pinned interpreter. CLI release archive sizes remain absent until the
selected-family `publish.yml` tag job records all six assets for the matching
CLI page. WASM bundle sizes remain absent until the pinned wasm-pack and
wasm-opt jobs produce the reviewed browser artifacts for the two WASM pages.
These are release or human measurements, not values a native workspace test
can reproduce, so F-X130 publishes no placeholder number for them.

### F-X131, Retain only the namespace declarations a root attribute uses (S)

F-X128 retains producer root attributes on `CT_P`, `CT_R`, and `CT_SectPr`, but
`capture_root_attribute_record` records every namespace declaration on the
source element, including declarations no retained attribute uses. The existing
alias machinery already materializes a binding onto each element that needs one,
so a declaration used only by a child is emitted twice, once on the modeled root
and once on the child. Retain a declaration only when a retained attribute uses
its prefix.
**Depends on**: F-X128.
**Test gate**: regression.
`a_section_root_retains_no_namespace_declaration_its_attributes_do_not_use`
proves the redundant declaration is gone, that a declaration a retained
attribute does use is still written, and that expanded-name precedence still
resolves.

### F-X132, Match a retained namespace owner by structure, not by identity (S)

F-X128 gave `CT_R` and `CT_P` root-attribute retention and F-X131 keeps the
declaration a retained attribute's prefix needs, so every retained paragraph
and run is written with a `w` binding that the document root already owns.
`prepare_staged_package` flushes the document part before
`canonicalize_drawing_ids` reads it back, so
`nested_modeled_namespace_owners` in `crates/rdocx/src/document.rs` sees those
redundant declarations and treats each retained element as a nested namespace
owner. Two runs that agree on every retained fact then own each other's
declaration equally, and `replay_nested_namespace_declarations` fails closed
with `cannot identify retained 'r' nested namespace owner after mutation`.
A declaration that rebinds
a prefix to the URI already in scope resolves no name differently, so it owns
no namespace and must not make an element an owner.
**Depends on**: F-X128, F-X131.
**Test gate**: regression.
`accepting_revisions_still_saves_when_runs_carry_revision_identities` proves a
redlined document whose runs carry `w:rsid` identities accepts, saves, reopens
and keeps every identity attribute, while a genuinely rebinding declaration on
two indistinguishable owners still fails closed.

### F-X133, Stop rebinding a canonical prefix on every retained element (S)

Retained producer attributes keep their bindings in the private record, while
serialization omits same-URI declarations already guaranteed by the part
root. The main document guarantees `r` and `mc`, and writes canonical `wp`
unless a retained root binding claims that prefix. Headers and footers follow
the same `wp` rule alongside guaranteed `r`, and note parts guarantee `r`.
The existing canonical `w` and `w14` behavior remains. A regression pins one declaration of every
guaranteed prefix at the document root with producer attributes, a new binding,
and an unmodelled child preserved through reopen. Standalone paragraphs and
comments retain local bindings.
**Depends on**: F-X131, F-X132.
**Test gate**: regression.
`a_retained_element_does_not_rebind_a_prefix_its_part_root_declares` proves
document serialization emits no redundant canonical declaration, retains the
producer attributes and unmodelled child, and writes a genuinely new binding.

### F-X134, Keep Python story hyperlink snapshots linear (S)

The owned story hyperlink projection batches story owners, items, and namespace
scopes, but hyperlink text extraction reparses the complete physical story from
byte zero for every link. A document with one hyperlink per paragraph therefore
does quadratic prefix work even though the public Python snapshot API promises
one bounded native inventory per accessor.

Collect hyperlink spans before materializing their public records, inventory
the exact namespace scope at every hyperlink start in one source pass, and
extract each hyperlink text from its namespace-complete bounded fragment. Keep
relationship resolution, physical source order, nested-owner isolation, and
deduplication unchanged.
**Depends on**: F-X116.
**Test gate**: regression.
`story_link_snapshots_do_not_rescan_story_prefix_per_link` counts skipped story
prefix work and proves that doubling a hyperlink-rich story does not restart a
full-document scan for each link. The installed Python
`test_python_story_inventory_scales_linearly` gate must pass on the hosted
macOS binding runner without relaxing its scaling bound.

**Delivered.** Story hyperlink snapshots now inventory each physical source's
item and hyperlink namespace scopes in bounded passes, then extract link text
from the namespace-complete hyperlink fragment. The native regression reports
zero repeated prefix bytes, the unchanged Python scaling test passed twenty
consecutive runs, and the complete installed Python suite passed 67 tests.

### F-X135, Integrate PRs 146 through 151 and resolve unassigned reports (L)

Integrate the exact reviewed heads of contributor PRs 146 through 151 after
F-X134 restores the hosted Python gate. Preserve the contributor's focused
commits where their behavior remains correct, reconcile the overlapping
PowerPoint facade and binding surfaces as one coherent API, and re-record
combined package measurements only after the integrated tree is final. PR 148
also requires the deterministic golden-PNG baseline that its current head did
not update even though its intentional layout change moves three reviewed
rasters.

Resolve open Issues 134, 135, 136, 139, and 140. Contributor PRs 153 and 154
cover the same reports and supply additional regression cases. Comparison must
track paragraph formatting when producer revision identities are present, treat
an empty paragraph-property shell as absence, and
accept a reordered drawing paragraph without printing raw model bytes in a
failure. A save must retain an authored `nil` border token and preserve every
unchanged modeled part and relationship part byte for byte. Issue 138 remains
open because PR 148 addresses only paragraph spacing, cell margins, and border
bands. It does not implement the reported line-height and row-splitting gaps.

**Depends on**: F-X134.
**Test gate**: regression.
`no_op_save_preserves_every_unchanged_part` proves DOCX and PPTX saves retain
the exact bytes of modeled parts and relationship parts whose typed state did
not change, while a targeted edit rewrites only its owned part and graph edges.

### F-X136, Fix table row breaks and footer-only pages (L)

Complete Issue 138 after the paragraph-spacing, cell-margin, and border-band
portion delivered by F-X135. A source-built page-height fixture places a
repeated-header table before an empty following paragraph and a heading with
`w:pageBreakBefore`. Correct row measurement and default row fragmentation
must not leave a page carrying only the footer. Splitting ordinary rows
preserves cell text order, border ownership, repeated headers, and body-layout
fragments. Rows with vertical merges remain whole until a safe merge-fragment
model exists. `w:cantSplit` moves a row whole when
it fits on the next page. Explicit exact row heights retain their clipping
contract. The private reporter document is unavailable, so the source-built
cases pin the reproducible boundary rather than claiming its exact 53-page
render has been reproduced.

**Depends on**: F-X135.
**Test gate**: regression.
`table_row_breaks_before_footer_only_page_and_repeats_header` asserts the
footer-only page is absent, every body line appears once in reading order,
and the table header repeats on the continuation page.

### F-X137, Package and CLI safety contribution wave (L)

Review and integrate PRs 174, 178, 182, 185 and 197 against the current
sprint branch. Cover output refusal, atomic saves, root namespaces, empty
comments parts and package class selection. Reconcile shared package and
CLI changes without losing unrelated producer XML.
**Depends on**: F-X136.
**Test gate**: regression. The Issue 156, 157 and 164 reproductions, failed
save cases and unchanged-part checks pass on the combined prefix.

### F-X138, Word story and content contribution wave (L)

Review and integrate PRs 177, 179, 180, 191, 195, 202, 210 and 211.
Keep the stated stacks 195 before 202 and 210, and 202 before 211. Align
story visibility, replacement counts, direct body coordinates, comment run
positions and compatibility text box copies.
**Depends on**: F-X137.
**Test gate**: regression. Issue 163 and 172 entry points and the Issue
160 content-control location matrix pass on the combined prefix.

### F-X139, Word identity and comparison contribution wave (L)

Review and integrate PRs 183, 184, 190, 193, 198 and 205. Reconcile
identity preservation and comparison semantics with F-X138's changes in
`rdocx-oxml` and `rdocx/src/comparison.rs`.
**Depends on**: F-X138.
**Test gate**: regression. Identity-only changes create no redline, the
TOC rebuild accepts producer run attributes, and comparison option cases
pass on the integrated Word model.

### F-X140, Rendering and layout contribution wave (L)

Review and integrate PRs 175, 188, 196, 199, 200, 206 and 207. Own the
single reviewed hash baseline update from PR 188. Resolve PR 196's failed
Presentation fidelity corpus gate and PR 206's MSRV and Test failures before
either can land.
**Depends on**: F-X137.
**Test gate**: golden. The deterministic Word and presentation fidelity
gates and the output-stability harness pass with every expected delta
labelled and reviewed.

### F-X141, Word Python contribution wave (L)

The Word Python binding, stub and native facade expose the contributed table,
section, style, field, replacement, story, rendering and core-property APIs
from PRs 176, 187, 194, 201, 203 and 212 on the S76 prefix. Section updates
use layout defaults for missing partners, native new documents initialize
common Word styles, and inserted TOCs rebuild after heading edits. A separate
reviewed hash baseline records the output changes after F-X140. The remaining
Issue 168 checklist stays with F-X147.
**Depends on**: F-X139, F-X140.
**Test gate**: integration. The contributed Python workflow, typing smoke
and Rust parity cases pass after save and reopen.

### F-X142, Presentation Python contribution wave (L)

Review and integrate PRs 173, 181, 189, 192, 208 and 209. PRs 208 and
209 follow 189. Reconcile the shared shape, table, layout and binding
files before running the Issue 169 deck workflow. Complete its remaining
shape hyperlinks, shape and text range comments, and built-in table style
rendering alongside the contributed APIs.
**Depends on**: F-X140.
**Test gate**: integration. Python and Rust deck operations round-trip,
validate and render with correct shape geometry and table structure.

### F-X143, Revision listing and CLI story contribution wave (M)

Review and integrate PRs 186 and 204. PR 204 follows PR 198 from F-X139.
Verify the revised CLI text and validation behavior against the S76 story
and comparison prefixes.
**Depends on**: F-X139, F-X141.
**Test gate**: integration. Revision listing spans all stories and the CLI
detects malformed related parts and undefined styles in its stated scope.

### F-X144, Identity and producer matrices across operations (L)

Complete Issues 157, 159 and 160 after the contribution wave. Preserve
the attached identity and producer matrix rows as executable acceptance
cases, add the missing content-control walker locations and verify
`mc:Ignorable` on every edited part.
**Depends on**: F-X143, F-X151.
**Test gate**: regression. Both full matrices and the `add_picture` column
pass with no comparison refusal, dropped identity or lost producer part.

### F-X145, Comparison options and redline completion (L)

Complete Issue 161 after the option-binding and comparison PRs. Carry
edited-side comments through the redline, compare rebuilt TOCs and place
markers correctly after changed text, including PR 205's refused case.
**Depends on**: F-X143, F-X144.
**Test gate**: regression. Python and CLI options agree and redline accept
reproduces edited text and comment state in every specified case.

### F-X146, Word line height and inline picture spacing (L)

Complete both parts of Issue 162 and the rich-line part of Issue 226,
reviewing PRs 222, 225 and 237 against the integrated rendering prefix.
F-X163 completes Issue 226's plain-line fit after PR 242. Measure text
pitch with bundled fonts and prevent proportional spacing from scaling a
tall inline picture's height.
**Depends on**: F-X140.
**Test gate**: golden. The four-family, two-size, two-spacing pitch matrix
and the Word-exported picture fixture meet pinned expected geometry.

### F-X147, Complete rdocx Python production checklist (L)

Complete Issue 168 after F-X141 and F-X153. Address rich section story authoring,
transactional counted replacement and rendering parity in the integrated
build, then finish style mutation and removal, run removal, an XML or
package write path and text-anchored comments. Record a reviewed scope
decision for any intentionally unsupported long-tail operation.
**Depends on**: F-X141, F-X145, F-X153.
**Test gate**: integration. Every Issue 168 checklist example runs from
Python, or has an explicit accepted scope decision and documented fallback.

### F-X148, Complete rpptx Python production checklist (L)

Independently exercise F-X142's and F-X156's complete Issue 169 checklist against the
production deck fixture and cross-viewer output. Record any integration gap
found after S77 and repair it through a scoped follow-up rather than claiming
the checklist was completed twice.
**Depends on**: F-X142, F-X156.
**Test gate**: integration. The complete deck chain round-trips, validates
and renders, with every checklist item either passing or explicitly scoped.

### F-X149, Word fixture and workflow acceptance gate (L)

Convert Issue 158's attached fixtures, two matrices and two workflows
into repeatable Word acceptance evidence. Keep deterministic font mode and
review every expected hash delta. Exercise DOCX, its CLI and Python binding
after the narrower Word issues are repaired.
**Depends on**: F-X144, F-X145, F-X146, F-X147, F-X152.
**Test gate**: differential. The report workflow and both matrices pass
against their pinned reference outputs.

### F-X150, Reconcile issue closure evidence (M)

Audit every acceptance criterion in the 22 open Issues 156 through 172,
215 through 217, 226 and 227 against the integrated S76 to S82 result.
Issue 158 closes last. Do not infer acceptance from a PR merge.
**Depends on**: F-X149, F-X158.
**Test gate**: integration. Each criterion has a passing artifact or an
explicitly unresolved issue, and the final sprint verify and review gates
pass before any closure action.

### F-X151, Word preservation and comparison PR intake (L)

Review PRs 214, 228, 229, 232, 233 and 239 after S77. Reconcile story
export, lexical validation, field text and TOC comparison without dropping
unmodelled XML.
**Depends on**: F-X143.
**Test gate**: regression. Producer, compare and package round trips pass on
the combined prefix with the hash harness unchanged or a reviewed delta.

### F-X152, Full-story CLI diff and count repair (M)

Review PR 236 and complete Issue 227 across cells and related stories.
**Depends on**: F-X143, F-X151.
**Test gate**: regression. The issue reproducer locates every changed story
paragraph and counts each changed paragraph once.

### F-X153, Word Python supplemental contribution (M)

Review PR 220 for anchored CLI comments, numbering and run removal. Reconcile
its overlap with F-X141 before finishing the Issue 168 checklist.
**Depends on**: F-X141, F-X144.
**Test gate**: integration. Python and CLI comment coordinates, numbering and
run removal pass after save and reopen.

### F-X154, Presentation text and preservation repair (M)

Review PRs 218 and 223 and complete Issues 215 and 216. Preserve unmodelled
`a:bodyPr` attributes and give text-frame line feeds authoring semantics.
**Depends on**: F-X142.
**Test gate**: regression. Unedited text bodies remain byte-equivalent where
required, and assigned line feeds survive layout, validation and rendering.

### F-X155, Presentation drawing API contribution (L)

Review PRs 219, 221, 224, 230 and 234. Replay PR 219 after 189 and PR 234
after 207. Reconcile hyperlinks, line ends, shadows, preset geometry and
connector style in schema order.
**Depends on**: F-X142, F-X154.
**Test gate**: integration. The authored effects and links reopen in
python-pptx, validate and match the pinned cross-viewer renders.

### F-X156, Presentation slide and table contribution (L)

Review PRs 231, 235 and 238. Replay PR 231 after 181 and reconcile scoped
replacement and slide import against F-X142's built-in table style resolution.
**Depends on**: F-X142, F-X155.
**Test gate**: integration. Imported and edited decks reopen, validate and
render without losing media, notes or relationships.

### F-X157, Complete deck-chain authoring checklist (L)

Finish all six Issue 217 items after their PRs, including scope decisions
where explicitly allowed. Check the complete chain in both Python APIs and
independent viewers.
The acceptance chain changes a shape's preset, sets its direct outer shadow,
suppresses a connector's theme effect, and adds a line end before importing a
slide with media and notes and replacing text at slide and frame scope. The
saved package is read by python-pptx 1.0.2, validated by the rpptx CLI, and
rendered by LibreOffice 26.2.5.2 and deterministic rpptx at 72 DPI. Each item
has a scoped raster comparison with the tolerance in the testing strategy.
No authoring operation needs a fallback. Pinned LibreOffice and structural
reopen provide viewer evidence where PowerPoint 16.104 is unavailable.
**Depends on**: F-X148, F-X155, F-X156.
**Test gate**: differential. Each item passes python-pptx reopen, `rpptx
validate` and LibreOffice versus rpptx rendering, or has a reviewed scope
boundary and fallback.

### F-X158, Presentation fixture and workflow acceptance gate (L)

Convert the attached deck workflow into repeatable acceptance evidence after
Issues 169, 170, 215, 216 and 217 are addressed.
**Depends on**: F-X140, F-X148, F-X154, F-X157.
**Test gate**: differential. The full deck workflow round-trips, validates
and matches pinned viewer outputs.

### F-X159, Word document validity baseline (M)

Review PR 240 after S82. Correct the package metadata and nested table output
that prevent a new document from opening in Word. Keep its intentional hash
change isolated and reviewed.
**Depends on**: F-X149.
**Test gate**: differential. Word opens the source-built document and nested
table, and the deterministic baseline changes only in the declared entries.

### F-X160, Tolerant style, drawing and measurement reads (L)

Review PRs 248, 249 and 250 after F-X159. Accept repeated style IDs and
multiple default table styles already present, duplicate drawing IDs within
one part, and decimal integer measurements without introducing new defects.
**Depends on**: F-X159, F-X147.
**Test gate**: regression. Both Issue 243 fixtures pass every style mutator,
and Issues 246 and 247 pass read, edit, save and reopen with the specified
rounding and drawing identity behavior.

### F-X161, Compact Word XML and namespace preservation (L)

Review PR 251 after F-X160. Serialize only changed parts compactly, declare
`w` once on the root and preserve unknown subtrees and producer attributes.
Own one labelled and reviewed baseline change for this sprint.
**Depends on**: F-X144, F-X160, F-X169.
**Test gate**: round-trip. Issue 245's edited package retains untouched
regions and valid namespaces, and its 20 declared hash entries reconcile.

### F-X162, Per-paragraph section width and pagination (M)

Review PR 241 after F-X161. Resolve section width at each paragraph rather
than using the final section's width for the whole document. Own one reviewed
baseline change for this sprint.
**Depends on**: F-X161.
**Test gate**: golden. Mixed-section paragraphs, tables and page boundaries
match the pinned Word render with deterministic fonts and declared hashes.

### F-X163, Plain-line trailing-space fit (M)

Review PR 242 after F-X146 and F-X162. Complete Issue 226's plain-line
symptom while preserving the rich UAX 14 correction from PR 222. Own this
sprint's labelled hash and golden pixel baseline change.
**Depends on**: F-X146, F-X162.
**Test gate**: golden. Both paths break at Word's reported widths without a
leading space or punctuation error, and all expected deltas are reviewed.

### F-X164, Added shape theme style (M)

Review PR 252 after PRs 207, 230 and 234. Emit an ordered `p:style` for new
shapes and verify its visible theme fill or line.
**Depends on**: F-X155, F-X169.
**Test gate**: differential. Source-built shapes reopen in python-pptx and
PowerPoint and render visibly in PowerPoint, LibreOffice and rpptx.

### F-X165, Python and CLI tracked revision view (M)

Review PR 256 after the S77 revision inventory. Expose accepted and tracked
views consistently in Python and the CLI, rejecting invalid selectors.
**Depends on**: F-X143, F-X150, F-X169.
**Test gate**: integration. Issue 253's old and new text appears in the
selected PDF and CLI output under pinned Poppler, with Python parity.

### F-X166, Picture and final-block comparison revisions (L)

Review PR 257, PR 258, PR 260 and stacked PR 261 in that order. Preserve
both image media and final paragraph properties through accept and reject.
Reconcile shared comparison and revision code against F-X145 and F-X165.
**Depends on**: F-X145, F-X165.
**Test gate**: differential. Issue 254's three picture cases agree with Word
for Mac, and Issue 255's five final-block pairs open in Word with correct
revision marks, content and properties in both directions.

### F-X167, Accepted-view exporters and readers (L)

Review PR 259 after PR 256 and the content-control exporter work, then PRs
262 and 263. Make HTML, Markdown, plain text and layout agree on deleted
paragraph and row visibility without losing retained content.
**Depends on**: F-X151, F-X165, F-X166.
**Test gate**: regression. Every accepted-view output agrees after save and
reopen, and the Python bindings gate that fails on PR 259 is green.

### F-X170, High-level Word style formatting API (M)

Address Issue 264 with convenient paragraph and run formatting methods on the
existing `StyleBuilder`. Keep `Document` style create, update, lookup, default
selection and removal as the management surface. Demonstrate a custom style
that sets alignment, spacing, indentation, font, size, bold and colour without
constructing `CT_PPr` or `CT_RPr` directly. Preserve the typed property escape
hatch and imported unmodelled XML. Save, reopen and resolve the effective style
against the authored paragraph and run.
**Depends on**: F-246, F-X169.
**Test gate**: round-trip. The convenient settings survive save and reopen,
apply to document content and match their typed property equivalents.

### F-X171, Pin LibreOffice for macOS Python acceptance (S)

The S84 main merge passed the local full and source-built Python gates, but its
hosted `Python bindings (rpptx)` job failed the Issue 158 deck workflow because
the macOS job installed Poppler without LibreOffice. Download the reviewed
LibreOffice 26.2.5 macOS aarch64 image with a fixed SHA-256, mount it for the
job, verify build 26.2.5.2, and expose `soffice` to the complete presentation
binding suite. Keep the Linux viewer jobs and their existing installer intact.
Add a workflow assertion that prevents this macOS oracle setup from silently
disappearing. After hosted `main` CI passes, reconcile the 32 S84 PRs and nine
issues using their already reviewed criterion evidence, with Issue 158 last.
**Depends on**: F-X168.
**Test gate**: workflow regression. The CI contract rejects missing or
bypassed pinned viewer setup, the exact DMG digest and mounted build identity
match the reviewed oracle, and the full local presentation binding suite
passes. The hosted presentation job and aggregate required CI gate must pass
at the S85 close boundary before any S84 contribution closure.

### F-X172, Unified release artifacts and provenance (L)

Address [Issue 266](https://github.com/tensorbee/rdocx/issues/266) by making
each new stable or incubating tag select its Rust crates, CLI binary and Python
distribution at one matching version. Build the six CLI archives, six
`cp39-abi3` wheels and source distribution for that family. Publish one GitHub
release containing all thirteen files and one `SHA256SUMS` covering each of
them. Generate GitHub build provenance attestations for every CLI archive, wheel
and source distribution. Verify each downloaded subject with `gh attestation
verify FILE -R tensorbee/rdocx`. Preserve the build-only manual wheel
preflight and PyPI trusted publishing with no long-lived token. Keep old
release tags immutable. Release new tags from the exact reviewed `main` merge
SHA after sprint close. Update the release command, workflow contracts, tests
and the build and toolchain HLD for the unified family contract.
**Depends on**: F-X111, F-X094f.
**Test gate**: release workflow regression. Mutation checks reject a missing
asset or attestation, a checksum omission, a mismatched family or version,
untrusted PyPI publication, premature GitHub release creation, and partial
registry publication reported as success. Manual dispatch remains build-only.

### F-X173, Prepare unified rpptx 0.13.0 family (M)

Prepare the minor release of the 15 shared OOXML and PowerPoint crates,
`rpptx-cli` and the `rpptx` Python distribution at 0.13.0 from the reviewed S86
source. Record version and internal pin changes, metadata, compatibility and
contributor notes under `rpptx-v0.13.0`. Complete local preparation at the
dependency checkpoint, then pass the full gate and clean review on the final
integrated S86 result. After `/close-sprint` merges the reviewed source
to `main`, `/release` verifies that main merge SHA, obtains separate final
approval, and checks every crates.io and PyPI version, asset, checksum,
attestation, release note, owner role and contributor notification.
**Depends on**: F-X172, F-X133, F-271, F-272, F-273.
**Test gate**: release preparation. The local dry run, metadata contract,
build-only wheel preflight, scoped verification and zero-finding microscope
pass on the prepared source. The integrated full gate and clean sprint review
follow both preparations at S86 closure. Publication follows `/close-sprint`
from `main` with its own final approval and hosted verification.

### F-X174, Prepare unified rdocx 0.15.0 family (M)

Prepare the minor release of the seven stable Word crates, `rdocx-cli` and the
`rdocx` Python distribution at 0.15.0 from the same reviewed S86 source.
Record version and internal pin changes, metadata, compatibility and
contributor notes under `v0.15.0`, including the S85 to S86 work and Issue
266's release changes. Complete local preparation with the selected-family
metadata contract, exact package dry run, host wheel and source distribution
rehearsal, scoped gate, and zero-finding review. The integrated S86 source then
passes the full gate and clean review. A six-platform manual build-only
rehearsal runs on the final pushed sprint SHA before closure. After
`/close-sprint` merges the reviewed source to `main`, `/release` verifies
that main merge SHA, obtains separate final approval for this tag, and checks
every crates.io and PyPI version, asset, checksum, attestation, release note,
owner role and contributor notification.
After both family releases pass, comment on Issue 266 with the published
`rpptx-v0.13.1` and `v0.15.0` numbers and links to their verified releases.
**Depends on**: F-X173.
**Test gate**: release preparation. The local dry run, metadata contract,
build-only wheel preflight, scoped verification and zero-finding microscope
pass on the prepared source. The integrated full gate and clean sprint review
follow both preparations at S86 closure. Publication follows `/close-sprint`
from `main` with its own final approval and hosted verification.

### F-X175, Refresh CLI archive evidence after release hardening (S)

The S86 main CI run found that the two CLI archive measurements still describe
the packages before the reviewed Windows CLI stack fix. Recompute the exact
`rdocx-cli` and `rpptx-cli` source archive footprints from the final tracked
tree and update their README rows and the enforced measurement inventory.
Keep all other release metadata and behavior unchanged. The focused S87 repair
is the reviewed source boundary for both prepared Issue 266 families.
**Depends on**: F-X174.
**Test gate**: release regression. The two CLI archive measurements match
fresh package builds on macOS and Linux, both README and release-regression
CI jobs pass, and the full gate remains green with 49 unchanged hash entries.

### F-X176, Repair unified release inventory and respin PowerPoint (M)

The first `rpptx-v0.13.0` tag passed platform builds and attestation checks,
then stopped before publication because `cargo publish --dry-run` did not leave
`.crate` files for the tag job's archive inventory. Retain that failed tag.
Check the unpacked package directories produced by the successful dry run,
and add a clean-target regression that rejects missing or extra selected
packages. Prepare PowerPoint 0.13.1 across all carriers and
notes, keep the stable Word family at 0.15.0, and prove both tag paths with
build-only rehearsal, full verification and a clean sprint review.
**Depends on**: F-X175.
**Test gate**: release regression. The clean-target package inventory check,
both family version and notes contracts, manual build-only artifact rehearsal,
hosted release regressions, full local gate and unchanged 49-entry hash harness
all pass before `/close-sprint S88` and fresh release approvals.

### F-X177, Accept unified fontdb source features (S)

Adopt [PR 269](https://github.com/tensorbee/rdocx/pull/269) from
`changjoon-park`, reviewed at `7949573b92fd988a682a11b8e674af85e5df622e`.
Cargo may enable `fontdb/memmap` through another dependency such as `usvg`.
The font source match compiles with that unified feature and reads the
additional source through `Database::with_face_data`. Retain the existing
binary and ordinary file paths and deterministic bundled-only construction.
No public API, dependency version or default feature changes.
**Depends on**: none.
**Test gate**: compilation regression. `cargo check -p oxml-layout --features
fontdb/memmap` fails on the claimed base and passes after the fix. Default,
no-default and no-default plus memmap checks and font tests pass, with all
49 hash entries unchanged. Record the contributor disposition for sprint close.

### F-X184, Safe comment ownership during content removal (L)

Resolve every criterion of [Issue 282](https://github.com/tensorbee/rdocx/issues/282), reported by `hadim`. Whole safely owned comment graphs removed with body, story, row or cell content lose their root, descendant replies and selectively owned commentsExtended, commentsIds and commentsExtensible entries. Partial cuts and comment-bearing detached fragments refuse atomically. Unprovable imported graph ownership refuses instead of discarding opaque XML. Add fallible native try_remove_content for Python and retain the legacy bool method with false on refusal and no panic. Raw all-story validation distinguishes an orphan from a reference-only comment or a linked reply. Preserve unrelated parts and source XML.
**Depends on**: F-X179, F-271.
**Test gate**: regression. `comment_removal_preserves_thread_closure` proves the reported failure before implementation and exact successful or refused behavior after save and reopen. Existing Rust, Python, typing and CLI entrypoints cover the complete issue criteria, with unrelated package members and opaque XML preserved. All 49 hash entries remain unchanged. Record reporter provenance and full acceptance for sprint close.

### F-X188, Preserve comment ownership when replacing or removing whole stories (L)

Resolve every criterion of [Issue 288](https://github.com/tensorbee/rdocx/issues/288), reported by `hadim`. Extend the completed F-X184 ownership transaction to default and first-page text header/footer replacement, raw and image replacement including even variants, and glossary entry removal. Complete safely owned threads and their selectively linked companions are removed together. Shared story targets retain comments while a section still references them, including reopened producer parts and different relationship ids reaching the same target. Preserve producer-owned parts and opaque references rather than deleting them to manufacture an ownership decrease. Add checked fallible native text setters for Python error propagation while retaining documented legacy wrapper conventions. Ambiguous ownership and partial cuts refuse before publication. Explicitly test whole endnote removal and all Issue288 variants rather than inferring acceptance from common helpers.
Issue [292](https://github.com/tensorbee/rdocx/issues/292) also requires
documented omission of comments from building-block creation, replacement,
fragment update, extraction and insertion. Filter qualified transferred
markers before comment dependency import. Isolate glossary-local ownership
from main comments even when numeric ids match, retain unrelated producer
parts and refuse ambiguous ownership atomically. Metadata-only updates and
general fragment behavior retain their existing contracts. Issue291 is
included as a separate field snapshot correction after this story. Issue281
remains open for F-184 and Issue264 remains excluded.
**Depends on**: F-X184.
**Test gate**: regression. `whole_story_removal_and_replacement_preserve_comment_closure` fails against the exact claimed Base for uncovered replacement and glossary routes, then passes source-built cleanup, shared-reference, companion, namespace and atomic refusal controls after save and reopen. Existing Rust, Python and CLI entrypoints cover the complete issue criteria. All 49 hash entries remain unchanged. Record reporter provenance and full acceptance for sprint close.

### F-X185, Expose comment anchor text and story location (M)

Resolve every criterion of [Issue 283](https://github.com/tensorbee/rdocx/issues/283), reported by `hadim`. Expose checked native and CommentRef anchor text and StoryRunRange, then frozen typed Python snapshots and CLI JSON locations. Accepted-view span text joins paragraphs with newline. Reference-only comments have no paired range and empty anchor text, while orphans have neither. Keep the seven-argument Python Comment constructor compatible through optional new defaults. Cover table cells, tracked insertions and block and inline goog_rdk wrappers.
**Depends on**: F-X184.
**Test gate**: regression. `comment_anchor_snapshots_match_accepted_story_spans` proves the reported failure before implementation and exact successful or refused behavior after save and reopen. Existing Rust, Python, typing and CLI entrypoints cover the complete issue criteria, with unrelated package members and opaque XML preserved. All 49 hash entries remain unchanged. Record reporter provenance and full acceptance for sprint close.

### F-X186, Move comment anchors without losing threads (M)

Resolve every criterion of [Issue 284](https://github.com/tensorbee/rdocx/issues/284), reported by `hadim`. Move a checked root comment's range and reference without replacing thread identity, metadata, replies or resolved state. Reuse staged story-range placement and support cross-story destinations where existing placement permits comments. Unknown ids, reply ids and unsupported destinations refuse atomically. Remove goog_rdk wrappers made empty solely by marker removal. Provide move-to-text with the existing add-comment body search scope and a CLI move command.
**Depends on**: F-X185.
**Test gate**: regression. `comment_moves_preserve_thread_identity` proves the reported failure before implementation and exact successful or refused behavior after save and reopen. Existing Rust, Python, typing and CLI entrypoints cover the complete issue criteria, with unrelated package members and opaque XML preserved. All 49 hash entries remain unchanged. Record reporter provenance and full acceptance for sprint close.

### F-X187, Scoped paragraph and cell text replacement (M)

Resolve every criterion of [Issue 285](https://github.com/tensorbee/rdocx/issues/285), reported by `hadim`. Add Python Paragraph.replace_text and Cell.replace_text with run-aware matching, optional expected count and document transaction atomicity. Expose Document.replace_text_at for a checked detached StoryItem to cover supported header, footer and note owners without giving snapshots an originating Document mirror. Preserve comment ranges, bookmarks and formatting outside a match. Keep unselected content and parts unchanged.
**Depends on**: none.
**Test gate**: regression. `scoped_text_replacement_preserves_unselected_content` proves the reported failure before implementation and exact successful or refused behavior after save and reopen. Existing Rust, Python, typing and CLI entrypoints cover the complete issue criteria, with unrelated package members and opaque XML preserved. All 49 hash entries remain unchanged. Record reporter provenance and full acceptance for sprint close.

### F-X190, Preserve cached text in multi-run complex field story snapshots (M)

Resolve [Issue291](https://github.com/tensorbee/rdocx/issues/291), reported by
Hadrien Mary (`hadim`) and contributed through
[PR287](https://github.com/tensorbee/rdocx/pull/287), semantic commit
`65365c4b2de49956f73c09bb326190e336db9bc8`. Bulk story snapshots and Python
StoryItem.text expose the stored result of a complex field spanning sibling
runs, matching existing direct story reads. Preserve one namespace context,
valid nested field and link coordinates, source XML, locations, ordering and
read-only revisions. No new public snapshot API. Run exclusively after
F-X188 and before F-282 resumes. Issue281 remains open for F-184 and Issue264
remains excluded.
**Depends on**: none.
**Test gate**: regression. `complex_field_story_snapshots_preserve_cached_text`
fails on the exact claimed Base through existing APIs, then passes actual
native and rebuilt Python controls across supported owners, nested fields,
links, aliases, namespace shadows and retained source bytes. All49 hash
entries remain unchanged. Record contributor provenance and full acceptance
before sprint close.

### F-X192, Complete the remaining Word bibliography catalogue (L)

Complete the unfinished Word bibliography catalogue scheduled for S98. F-282 delivers the native source-authoring foundation and its measured
formatter subset. This story owns the full pinned Word catalogue result
contract, without claiming the existing subset establishes complete parity.

Cover all seventeen schema source kinds, all twelve installed styles and all
223 documented ordinary bibliography locale selectors, plus any independently
established valid extensions. Retain the pinned style editions rather than
substituting newer editions. At the S90 development checkpoint, 210 of 223
dense APA locale grammars pass. Remaining selectors are1054,1105,1107,1108,
1109,1111,1112,1113,1115,1121,2117,2128 and2145. Existing captures are supporting
evidence. Completed own2117 and2145 controls and prepared Thai/Tibetan controls
do not count as implemented consumers.

Finish the remaining dense APA consumers, broader formatting across the other
eleven styles, sparse and repeated source properties, personal and corporate
contributors, multiple authors, missing author/date values and mixed scripts.
Complete multiple-source and empty-selection bibliography behavior, grouped
citations, locators, suppression, prefix/suffix, author/year disambiguation,
source and field locale precedence, application-default context and filtering.
Derive locale-aware sorting, numeric assignment and stable ties from
independent Word discriminators. Partial ICU or Core Foundation matches do not
establish the Word comparator. Do not invent an ASCII or en-US approximation.
A new collation dependency requires an approved design revision and exact
publication, MSRV, WASM, bundled-data, supply-chain and archive riders.

Keep exact source identities, opaque XML, rich run and paragraph properties,
IEEE table structure, physical field ownership and cache boundaries. Prove
source mutation, repeat update, save/reopen and atomic refusal across supported
stories. Equivalent namespace prefixes produce equal library results while
preserving imported XML and documenting the measured Word discrepancy.
Retain historical interrupted-update captures as cache-preservation evidence,
and use actual completed update and normal reopen captures for output claims.
Never generalize font coverage from a finite measured grapheme.

**Depends on**: F-282.
**Test gate**: differential. `full_bibliography_catalogue_matches_pinned_word`
checks exact source identities, instructions, selection, ordering, readable
text, rich properties and reopened packages across the complete independently
observed catalogue. No catalogue row is skipped, mapped by assumed language
alias or accepted from a cache fallback. All remaining branch and context
controls pass. Unsupported producer extensions still preserve caches and
metadata with diagnostics. Scoped verification, independent zero-finding
review, unchanged or explicitly reviewed harness output and all earned risk
riders are required before completion.

### F-X193, Preserve semantic mark highlights through nested HTML runs (S)

Assess Pedro Assumpcao's (`pedroassumpcao`)
[PR294](https://github.com/tensorbee/rdocx/pull/294) at immutable head
`63cd119dcb8fa9c367bf93141f79780db7f64886`. The HTML importer must carry the
semantic highlight of `mark` through nested inline children, including bold
and italic runs, while ordinary CSS backgrounds remain scoped to their own
elements. Unmarked siblings must not inherit the highlight. Preserve existing
inline formatting, importer behavior and producer XML on unrelated paths.

**Test gate**: regression. Nested bold and italic marked runs retain their
highlight after public import and save/reopen, with unmarked siblings and
ordinary CSS backgrounds as discriminating controls. Custom mark colours,
nested marks and child background precedence retain their distinct scopes.
Unrelated opaque sibling XML and package parts retain exact source bytes
through save/reopen. Assess the contribution
against current main and record actual scoped verification and clean review.

### F-X194, Complete Python table text and indentation APIs (M)

Resolve `hadim`'s Issues
[295](https://github.com/tensorbee/rdocx/issues/295) and
[300](https://github.com/tensorbee/rdocx/issues/300) through existing table and
binding types. PowerPoint `Cell.text_frame` returns the same public TextFrame
surface used by shapes, including paragraphs, runs, font properties,
vertical_anchor and word_wrap. Users can add paragraphs and set alignment,
spacing, size, name, bold and colour without replacing the editable table with
shapes. Expose Cell.vertical_anchor directly if the existing text-frame API
does not provide it. Retain ownership, stale-handle and merged-cell contracts.

Word `Table.indent` reads and writes Length values and accepts None to remove
`w:tblInd`. Support negative values in the checked Rust authoring path and
Python setter as well as positive and zero values. Respect the existing Word
alignment, margin and compatibility placement rules rather than introducing
a second positioning policy. Invalid inputs fail without partial mutation.

**Test gate**: regression. Reproduce both missing Python APIs on the claimed
base, then verify installed Python cell text-frame edits and signed table
indentation through save/reopen and actual PDF/raster output. Include two
paragraphs, merged-cell ownership, stale handles, removal of explicit indent,
negative/zero/positive values and existing alignment/margin controls. Use
existing integration entrypoints and public objects.

### F-X195, Honor caller fonts and variable styles across render paths (L)

Resolve `hadim`'s Issues
[296](https://github.com/tensorbee/rdocx/issues/296) and
[297](https://github.com/tensorbee/rdocx/issues/297) as one font-selection
contract across Word and PowerPoint measurement and output paths.

Provide consistent `--font-dir` handling on every CLI command that lays out
text, including raster/PDF convert, render and thumbnail. An output format
that cannot consume the option reports an error rather than silently ignoring
it. Every Python render and layout entrypoint accepts caller fonts and font
directories with the same semantics as Word Document.to_pdf. Cover Word page
PNG, SVG, selected/all-page rendering and PowerPoint slide/notes PDF,
selected/all-slide and all-notes raster rendering and text_layout. Fit checks,
PDF and previews use the same face selection and caller-font precedence.

Resolve variable fonts to the requested weight and italic/slant instance for
both layout metrics and output glyphs. Bold selects a matching named or axis
instance, normally wght700. Italic uses an appropriate face or ital/slnt axis.
Instantiate embedded outlines or apply variation during subsetting so PDF and
raster output reflect the selected style. Where no requested face or instance
is available, use a verified synthetic style, never regular glyphs under a
misleading Bold font name. Preserve static-font, bundled-font, fallback and
font-licence behavior. Any dependency change earns the packaging, MSRV, WASM,
archive and supply-chain riders in the approved design.

**Test gate**: regression. A caller-only family absent from system discovery
produces consistent CLI and installed Python Word/PowerPoint PDF, PNG and
applicable SVG/notes/fit results. Pinned variable-font controls independently
prove different regular/bold outlines and matching layout metrics, italic
selection and truthful embedded faces. Use deterministic font mode and
existing generated or appropriately licensed fixture conventions. Cover
invalid directories, unsupported formats, default/bundled/static fonts and
repeated rendering. Declare and independently review every expected rendering
delta before moving the exclusive hash baseline.


PR [315](https://github.com/tensorbee/rdocx/pull/315) entered the next rolling
refresh at immutable head `af388f255d3b178aaa0aef03313034b815c71eb2`. It closes
Issues296 and297 and belongs to existing F-X195, with Issue313 crediting that
same implementation. No new story is created. Read the complete changed
files, comments and reviews before claiming font work. Reuse accepted loader,
render-path and instance changes, then implement uncovered approved criteria.
Its stated omissions include synthetic italic, bundled variable instances and
caller-font handout/PDF-A paths. Its fallback on subset failure, directory
precedence and synthesis geometry must be reconciled against the approved
plan. Contributor gate claims are not local evidence. Archive measurements
will be generated from actual integrated source.

### F-X196, Validate visible paragraph content without false empty warnings (S)

Resolve `hadim`'s
[Issue298](https://github.com/tensorbee/rdocx/issues/298). CLI validation must
not classify a paragraph as empty merely because its text projection trims
to an empty string. Paragraphs containing a drawing, picture, object, chart,
equation, field, symbol, tab, break, footnote/endnote reference or a content
control containing visible content are nonempty. Align a qualified read-only
main-part content scan with the recursive body paragraph inventory. Exclude
direct body and direct nested cell tables and unsupported wrappers, and enter
control-owned tables. Properties, range markers, deleted content
and producer page-break hints remain empty. Do not mutate the document or
discard opaque source XML. Truly empty
paragraphs retain the existing warning and metadata checks remain intact.

**Test gate**: regression. The reported three-picture document has no empty
paragraph warning. Independent controls cover every listed content kind,
content controls, text/whitespace-only and truly empty paragraphs, with
unchanged title and author diagnostics and no document mutation.

### F-X197, Unify Python colour inputs and font colour formats (L)

Resolve `hadim`'s
[Issue299](https://github.com/tensorbee/rdocx/issues/299) across both Python
families. Every public colour-setting parameter or property accepts RGBColor
and six-digit hex strings with or without a leading hash. Scalar RGB getters
return RGBColor consistently, whose string form is the hex value. Font.color
returns a colour-format object supporting writable rgb and the available type
and theme_color model, so the python-docx/python-pptx font.color.rgb idiom
works. Retain direct font.color assignment as a compatibility shortcut.
Preserve existing fill, line, shadow and theme format semantics rather than
flattening theme colours into guessed RGB values.

Cover style creation/update, font colour, table and cell borders, cell and run
shading, and every other existing colour-taking public call in both families.
Invalid types raise TypeError naming the affected parameter, accepted forms
and actual type. Invalid hex values receive explicit validation errors and
failed assignments leave source state unchanged. Update existing stubs,
examples and typing/runtime checks with the approved compatibility decision.

**Test gate**: regression. Installed Word and PowerPoint bindings accept both
input forms at every inventoried setter, return consistent RGB values and
support the nested font.color.rgb idiom, direct assignment and existing theme,
fill, line and shadow APIs. Save/reopen, malformed inputs, unset colours,
stale handles and actual rendering distinguish correct formats from coercion
or source loss. Strict typing and stub checks agree with the runtime API.

Shared expanded acceptance from Issues303 and308 remains owned by F-X197:
one concrete PyO3 extractor in existing oxml-py-support serves both real
bindings, with surface-specific None/auto behavior retained. All scalar RGB
setters include legacy triples and strict optional-hash ASCII hex validation,
including parameter-qualified surrogate and channel overflow errors before
mutation. Unconditional live font formats use existing owner paths and move
direct scalar reads to font.color.rgb. Word theme edits retain cached RGB and
tint/shade, while native tint arithmetic stays unchanged. PowerPoint same-kind
edits preserve transforms and exact foreign/unmodeled children, and kind
changes retain only shadow alpha. Existing enum/export files expose the
supported MSO_THEME_COLOR slots. Finite brightness edits change only existing
luminance transforms and refuse booleans and nonfinite values atomically.
Installed regressions, deterministic theme/brightness pixels, strict typing,
stubs and package/source-preservation riders distinguish API acceptance from
rendering or compatibility evidence. Later parity stories reuse this result.

### F-X198, Preserve alternate text-box copies during scoped replacement (M)

Resolve `hadim`'s [Issue301](https://github.com/tensorbee/rdocx/issues/301), a
follow-up to Issue285. Positive scoped replacement of a checked text-box
paragraph refuses with an explicit error when another qualified Choice or
Fallback text-box representation shares its physical MC AlternateContent.
The same guard covers a selected table cell inside the text box and leaves
the complete live document and package unchanged. Count mismatches and zero
no-ops retain their existing outcomes before this guard.
Preserve run formatting, sibling text boxes, comments, namespace contexts and
opaque producer XML. Match physical alternate ownership rather than identical
text. Existing document-wide replacement semantics remain unchanged.

**Depends on**: F-X187.
**Test gate**: regression.
`scoped_text_box_replacement_refuses_alternate_copies_atomically` proves the
Issue301 Choice-only failure at the claimed Base, then atomic refusal with
complete byte preservation. Installed Python maps
refusal to RdocxError. Controls distinguish single-representation boxes,
multiple identical boxes, stale locations, count mismatch and unequal or
ambiguous alternates through save/reopen.

### F-X199, Model namespace-qualified empty table cell margins (S)

Adopt `pedroassumpcao`'s independent
[PR302](https://github.com/tensorbee/rdocx/pull/302) at immutable head
`7ac2851cb61b5e7b26427004517cc0cd4db0dbd9`, based on
`733ce6f7b2b816c5760692abf5c99d68b29ae897`. Qualified self-closing `w:tcMar`
with no attributes except namespace declarations must model the same empty
`CT_TblCellMar` as the expanded empty form. Ordinary cells therefore expose
`has_cell_margins()` without falsely reporting unmodeled properties.
Preserve real unknown attributes and foreign or rebound namespace lookalikes
as exact raw XML. Keep existing absolute cell-property schema slots and all
unrelated source content. No public API, dependency or release version change
is required. Assess updated contributor heads before implementing uncovered
criteria and record actual local evidence rather than contributor test claims.
Locally measured package archive records accompany the changed native source.
Preserve actual-host provenance, inventory counts, compression tolerances and
historical performance observations instead of copying foreign-host records.

**Depends on**: none.
**Test gate**: regression. Both self-closing spellings, expanded empty margins,
Word aliases and default namespaces produce the same typed value. Foreign,
rebound and genuinely attributed controls retain exact bytes. Existing typed
mutation keeps unsupported siblings in schema order. A source-built 7-by-3
table retains all 21 cell texts and correct reader facts before and after
save/reopen. Use existing unit and integration entrypoints and require the
deterministic hash harness to remain unchanged. Issues264 and281 stay excluded.

### F-X200, Complete Python Word formatting and list parity (L)

Resolve [Issue303](https://github.com/tensorbee/rdocx/issues/303) in S91,
part of [Issue314](https://github.com/tensorbee/rdocx/issues/314)'s everyday
coverage checklist. Expose superscript, subscript, caps, spacing, strike, hidden, language/script fonts and RTL. Add paragraph tabs, borders, shading, outline and bidi, extended style properties, document defaults, list helpers, restart/start overrides and checklists. Reuse F-X197 for both bindings' colour contract. Plain instances share abstract-definition counts, while explicit override consumption and rearming retain concrete instance ownership. Opted-in section events defer base-start initialization without consuming an unused override on the first item. EPUB uses the selected native table context for counters, while ODT reports its bounded shared-continuation loss. Preserve concrete source identity, explicit restarts, bounded supported constructs and authoritative navigation results.

**Depends on**: F-X197.
**Test gate**: regression. Reproduce each missing operation or reported defect
through the installed public API on the claimed Base before implementation.
Exercise all Issue303 acceptance criteria through save/reopen, native
rendering where applicable, malformed/atomic refusal controls and preserved
unmodelled XML. Python surfaces require accurate stubs, strict typing and
stubtest. CLI surfaces require help/reference and existing integration tests.
Use deterministic fonts and pinned native oracles for output claims. Record
Google Docs/Slides import compatibility as best effort, never a CI guarantee.
Reuse prerequisite evidence for shared fixes and test the integrated behavior.
Require scoped verification and independent zero-defect, zero-smell review.

### F-X201, Complete Python section stories and page authoring (L)

Resolve [Issue304](https://github.com/tensorbee/rdocx/issues/304) in S91,
part of [Issue314](https://github.com/tensorbee/rdocx/issues/314)'s everyday
coverage checklist. Repair inherited section geometry, orientation dimension swaps and incomplete pgSz validation. Enable even-page stories coherently. Add live header/footer paragraphs, tables, pictures and fields, first-page/link controls, footnote/endnote creation, deletion and numbering, run page/column breaks, page colour, watermarks and borders. Accept documented Length values without silent unit confusion.

Live section handles coexist with immutable snapshots. The six story slots
resolve ordinary rich elements in their physical owners, with checked styles,
fields, pictures, nested tables and note references. New section geometry does
not clone related-story references. DrawingML text and image watermarks retain
real text or image source and checked rotation and alpha. Source-qualified
replacement refuses changed opaque owners. Styled note references shrink and
raise once, preserving explicit position shifts. Native typeface substitution
and print-background preferences are reported separately from deterministic
repository paint.

The new DrawingML text watermark route admits only opacity 0.5 and refuses other requested values atomically. F-X219 retains the unfinished full-range DrawingML text opacity work now scheduled in S98 after the original user-approved S96 carry. Legacy VML text opacity and DrawingML image opacity remain unchanged.

**Depends on**: F-X206.
**Test gate**: regression. Reproduce each missing operation or reported defect
through the installed public API on the claimed Base before implementation.
Exercise all Issue304 acceptance criteria through save/reopen, native
rendering where applicable, malformed/atomic refusal controls and preserved
unmodelled XML. Python surfaces require accurate stubs, strict typing and
stubtest. CLI surfaces require help/reference and existing integration tests.
Use deterministic fonts and pinned native oracles for output claims. Record
Google Docs/Slides import compatibility as best effort, never a CI guarantee.
Reuse prerequisite evidence for shared fixes and test the integrated behavior.
Require scoped verification and independent zero-defect, zero-smell review.

### F-X202, Complete Word tables pictures and internal links (L)

Resolve [Issue305](https://github.com/tensorbee/rdocx/issues/305) in S91,
part of [Issue314](https://github.com/tensorbee/rdocx/issues/314)'s everyday
coverage checklist. Reuse signed removable table indentation from F-X194. Add empty rows, nested tables, table look/style/layout, merge-aware column insertion/deletion and cell splitting. Expose picture options, run/cell pictures, identity-specific resize and picture inventory. Add bookmark/heading hyperlinks and tooltips. Complete synchronized scoped alternate text-box edits beyond F-X198's safe refusal, preserving physical owner identity and atomicity.

Checked table operations use logical grid topology and selected reference-column formatting. Picture is a factory-created physical snapshot, and Python relationship-wide sizing is explicitly named set_picture_sizes_for_relationship. Internal links validate the existing bookmark grammar and support checked related-story source paragraphs. Paired scoped edits publish every admitted physical counterpart together or refuse atomically.

**Depends on**: F-X194, F-X198, F-X206.
**Test gate**: regression. Reproduce each missing operation or reported defect
through the installed public API on the claimed Base before implementation.
Exercise all Issue305 acceptance criteria through save/reopen, native
rendering where applicable, malformed/atomic refusal controls and preserved
unmodelled XML. Python surfaces require accurate stubs, strict typing and
stubtest. CLI surfaces require help/reference and existing integration tests.
Use deterministic fonts and pinned native oracles for output claims. Record
Google Docs/Slides import compatibility as best effort, never a CI guarantee.
Reuse prerequisite evidence for shared fixes and test the integrated behavior.
Require scoped verification and independent zero-defect, zero-smell review.

### F-X203, Complete Python Word document operations and validation (L)

Resolve [Issue306](https://github.com/tensorbee/rdocx/issues/306) in S91,
part of [Issue314](https://github.com/tensorbee/rdocx/issues/314)'s everyday
coverage checklist. Expose HTML, Markdown, all-story text, ODT/RTF/EPUB export and word/character/page counts. Add existing template rendering, document/fragment import with style policy, typed custom/app properties, validation parity, LaTeX/MathML equations, content-control list/value updates and track-revisions settings. Reuse visible paragraph validation from F-X196 and section validation from F-X201. Content-control creation and tracked-edit authoring retain their later roadmap contracts.

Also resolve [Issue332](https://github.com/tensorbee/rdocx/issues/332) in the
shared native Markdown emitter, with whitespace outside emphasis, adjacent
equivalent spans coalesced and a separator between lists and tables. Resolve
[Issue334](https://github.com/tensorbee/rdocx/issues/334) by giving newly
authored WordCompatible profiles exactly one compatibilityMode15 setting,
while preserving Minimal and imported settings. Separate reviewed behavior
commits and measured output deltas cover both native provider corrections.

Also resolve [Issue339](https://github.com/tensorbee/rdocx/issues/339) with
[PR342](https://github.com/tensorbee/rdocx/pull/342), keeping qualified run
tabs/breaks and accepted field visibility consistent across all native, CLI
and Python story text views. Staged replacement edits visible owned controls
without changing tab stops, instructions, hidden owners or opaque source.
Namespace aliases/defaults/rebinding, simple/complex field break parity,
all-story ownership, repeat/reopen and late atomic refusal are required.
Complete cross-paragraph field graphs remain coordinated with F-X211.

Qualified checkbox updates admit default or aliased Word2010 roots, preflight the selected XML-safe scalar and font, preserve foreign source and publish all selected controls atomically. Typed export diagnostics, immutable equation snapshots, live metadata and checked physical fragment boundaries share the native operation providers. Strict installed typing and complete provenance qualify the public surfaces.

**Depends on**: F-X196, F-X201, F-X212.
**Test gate**: regression. Reproduce each missing operation or reported defect
through the installed public API on the claimed Base before implementation.
Exercise all Issue306 acceptance criteria through save/reopen, native
rendering where applicable, malformed/atomic refusal controls and preserved
unmodelled XML. Python surfaces require accurate stubs, strict typing and
stubtest. CLI surfaces require help/reference and existing integration tests.
Use deterministic fonts and pinned native oracles for output claims. Record
Google Docs/Slides import compatibility as best effort, never a CI guarantee.
Reuse prerequisite evidence for shared fixes and test the integrated behavior.
Require scoped verification and independent zero-defect, zero-smell review.

### F-X204, Complete shared CLI one-shot editing commands (L)

[Issue307](https://github.com/tensorbee/rdocx/issues/307) and its PR330
contribution share native/Python/CLI ordered counts, atomic refusal and one-shot
publication. Word exposes maps, regex, combined fields, physical image
extraction/inventory, typed metadata, tag fill and deterministic/body counts.
PowerPoint exposes slide lifecycle, exact notes text/file updates, core
metadata, maps and the common read-only fit provider with typed snapshots.
Footer/theme commands retain F-X208 ownership.

**Depends on**: F-X202, F-X203, F-X205, F-X207.
**Test gate**: regression. Reproduce each missing operation or reported defect
through the installed public API on the claimed Base before implementation.
Exercise all Issue307 acceptance criteria through save/reopen, native
rendering where applicable, malformed/atomic refusal controls and preserved
unmodelled XML. Python surfaces require accurate stubs, strict typing and
stubtest. CLI surfaces require help/reference and existing integration tests.
Use deterministic fonts and pinned native oracles for output claims. Record
Google Docs/Slides import compatibility as best effort, never a CI guarantee.
Reuse prerequisite evidence for shared fixes and test the integrated behavior.
Require scoped verification and independent zero-defect, zero-smell review.

### F-X205, Complete Python PowerPoint text fill and export parity (L)

Resolve [Issue308](https://github.com/tensorbee/rdocx/issues/308) in S91,
part of [Issue314](https://github.com/tensorbee/rdocx/issues/314)'s everyday
coverage checklist. Reuse cell text frames and colour formats. Add run baseline/spacing/language/script fonts, numbered bullets and bullet attributes, gradient/pattern/picture/transparency fills, background fills, table style/banding, core/app/custom properties, sections, media lifecycle, JPEG/TIFF, notes/handout PDF, PDF/A and ODP. Repair inherited template metadata and 16:9 placeholder geometry with reviewed deterministic behavior deltas.

**Depends on**: F-X194, F-X195, F-X197, F-X206.
**Test gate**: regression. Reproduce each missing operation or reported defect
through the installed public API on the claimed Base before implementation.
Exercise all Issue308 acceptance criteria through save/reopen, native
rendering where applicable, malformed/atomic refusal controls and preserved
unmodelled XML. The regression gate also checks all54 source-derived pattern
programs, conditional PPT gradient interpolation, multilingual physical font
slots and the bounded colour-grid cache budget. Python surfaces require accurate stubs, strict typing and
stubtest. CLI surfaces require help/reference and existing integration tests.
Use deterministic fonts and pinned native oracles for output claims. Record
Google Docs/Slides import compatibility as best effort, never a CI guarantee.
Reuse prerequisite evidence for shared fixes and test the integrated behavior.
Require scoped verification and independent zero-defect, zero-smell review.

Contribution PR318 at b1aa842bf531a65c70a49d4ef282033d26e64020 closes
Issue308 and belongs to this existing owner. Reconcile its full source with
this complete acceptance, retaining omitted App/custom properties and shared
prerequisite ownership. Contributor gate and template artifact values require
independent local derivation.

### F-X206, Complete PowerPoint shape authoring and live handles (L)

Resolve [Issue309](https://github.com/tensorbee/rdocx/issues/309) and
[Issue323](https://github.com/tensorbee/rdocx/issues/323) in S91,
part of [Issue314](https://github.com/tensorbee/rdocx/issues/314)'s everyday
coverage checklist. Resolve the rotated/flipped/scaled connector-group
render defect without dropping resolvable siblings, with owner diagnostics.
Expose alt text/title/decorative, flips, group/ungroup preserving rotated/flipped positions, glued connector endpoints, cropped picture placeholder insertion, cell vertical anchor, internal run slide links, highlight/small caps, alignment/distribution and native placeholder names. Keep layout handles across slide insertion and slide handles across title text changes without weakening stale-path safety.

Native and Python operations use staged owner-scoped publication, prepared
returned-handle capture and first causal retirement. Word retains conservative
structural invalidation, while presentation items survive unrelated edits and
supported relocation. Cell anchoring owns tcPr independently of bodyPr. Run
slide links retain qualified source namespaces and prune only unused owned
relationships. Picture placeholder replacement preserves physical identity,
source metadata, rectangle geometry and crop. Grouping retains opaque member
order and promoted namespace closure, with atomic unsupported-composition
refusals. Caps/highlight use the selected physical font and owned colour source.
Recoverable member diagnostics count actual fallback or omission without
silently dropping siblings or hiding fatal setup failures.

**Depends on**: F-X194, F-X197.
**Test gate**: regression. Reproduce each missing operation or reported defect
through the installed public API on the claimed Base before implementation.
Exercise all Issue309 acceptance criteria through save/reopen, native
rendering where applicable, malformed/atomic refusal controls and preserved
unmodelled XML. Python surfaces require accurate stubs, strict typing and
stubtest. CLI surfaces require help/reference and existing integration tests.
Use deterministic fonts and pinned native oracles for output claims. Record
Google Docs/Slides import compatibility as best effort, never a CI guarantee.
Reuse prerequisite evidence for shared fixes and test the integrated behavior.
Require scoped verification and independent zero-defect, zero-smell review.

### F-X207, Persist PowerPoint autofit and implement fit_text (L)

Resolve [Issue310](https://github.com/tensorbee/rdocx/issues/310) in S91,
part of [Issue314](https://github.com/tensorbee/rdocx/issues/314)'s everyday
coverage checklist. Persist computed normAutofit fontScale and line-space reduction, resize spAutoFit frames while keeping the anchor, implement fit_text and deck-wide refresh_autofit. Measure with the same caller fonts as rendering and expose fallback diagnostics. Compare stored values with pinned PowerPoint ground truth and verify rendered containment. F-X204 consumes this API for CLI fit.

Explicit refresh inventories slide, layout, master and notes owners and
intersects shared-owner contexts before staged publication. Normal fitting
requires separately reshaped Q and persisted S trials. Uniform fit uses the
largest permitted integer size without resetting unspecified run families.
Stored fractional rendering remains read-only. Shape-to-fit table cells and
unrepresentable anchors refuse atomically rather than claiming partial fit.

**Depends on**: F-X194, F-X195.
**Test gate**: regression. Reproduce each missing operation or reported defect
through the installed public API on the claimed Base before implementation.
Exercise all Issue310 acceptance criteria through save/reopen, native
rendering where applicable, malformed/atomic refusal controls and preserved
unmodelled XML. Python surfaces require accurate stubs, strict typing and
stubtest. CLI surfaces require help/reference and existing integration tests.
Use deterministic fonts and pinned native oracles for output claims. Record
Google Docs/Slides import compatibility as best effort, never a CI guarantee.
Reuse prerequisite evidence for shared fixes and test the integrated behavior.
Require scoped verification and independent zero-defect, zero-smell review.

### F-X208, Author PowerPoint footer fields themes and transitions (L)

Resolve [Issue311](https://github.com/tensorbee/rdocx/issues/311) in S91,
part of [Issue314](https://github.com/tensorbee/rdocx/issues/314)'s everyday
coverage checklist. Implement layout/master hf-aware slide-owned footer/date/number placeholder creation, deck/per-slide controls, skip-title and add_field. Expose placeholder format and theme colours/fonts. Render uncached slidenum and firstSlideNum with separate displayed and physical numbering. Legal hf-only policy remains latent until slide-owned fields exist. Author the requested common transitions with direction, duration and advance controls, lifting the specific existing non-goal. Add footer CLI and inspection using Python-visible operations.

**Depends on**: F-X197, F-X206.
**Test gate**: regression. Reproduce each missing operation or reported defect
through the installed public API on the claimed Base before implementation.
Exercise all Issue311 acceptance criteria through save/reopen, native
rendering where applicable, malformed/atomic refusal controls and preserved
unmodelled XML. Python surfaces require accurate stubs, strict typing and
stubtest. CLI surfaces require help/reference and existing integration tests.
Use deterministic fonts and pinned native oracles for output claims. Record
Google Docs/Slides import compatibility as best effort, never a CI guarantee.
Reuse prerequisite evidence for shared fixes and test the integrated behavior.
Require scoped verification and independent zero-defect, zero-smell review.

### F-X209, Edit PowerPoint masters layouts and themes (L)

Resolve [Issue312](https://github.com/tensorbee/rdocx/issues/312) in S91,
part of [Issue314](https://github.com/tensorbee/rdocx/issues/314)'s everyday
coverage checklist. Address shape edits and image relationships by owning slide/layout/master part. Add persisted master/layout backgrounds and shapes, master text styles, layout rename/duplicate/delete with usage refusal, showMasterSp, theme colours/fonts and apply_theme from deck, potx or thmx with optional masters/layouts. Verify logo inheritance, branded backgrounds and theme application without losing slide content. Selected import preserves destination theme root source and direct slide content, validates qualified opaque references and transports actual namespace/MC closure. Optional master import allocates fresh part/ID scopes, while explicit layout mapping retargets only the owning slide relationship.

**Depends on**: F-X205, F-X206, F-X208.
**Test gate**: regression. Reproduce each missing operation or reported defect
through the installed public API on the claimed Base before implementation.
Exercise all Issue312 acceptance criteria through save/reopen, native
rendering where applicable, malformed/atomic refusal controls and preserved
unmodelled XML. Python surfaces require accurate stubs, strict typing and
stubtest. CLI surfaces require help/reference and existing integration tests.
Use deterministic fonts and pinned native oracles for output claims. Record
Google Docs/Slides import compatibility as best effort, never a CI guarantee.
Reuse prerequisite evidence for shared fixes and test the integrated behavior.
Require scoped verification and independent zero-defect, zero-smell review.

### F-X210, Extend metric-compatible fonts and bullet fallbacks (L)

Resolve [Issue313](https://github.com/tensorbee/rdocx/issues/313) in S91,
part of [Issue314](https://github.com/tensorbee/rdocx/issues/314)'s everyday
coverage checklist. Reuse caller-font and real variable-instance work from
F-X195 for Issues296 and297. Map Georgia to original variable Gelasio and
Segoe UI to Selawik with explicit bounded advance, kerning and line-metric
limitations. Selawik italic uses declared synthesis, and Bold metric parity
is not implied. Aptos approximation diagnostics follow actual contributing
requests and physically authenticated selected faces, including warm replay.
Owned layout, byte-render companions, frame records, CLI and fit consumers
use the same successful output facts. Qualified Symbol/Wingdings fallbacks
preserve original source codes and use monochrome semantic Unicode coverage,
without original-outline parity or arbitrary private-use rewriting.
The exact approved3968-byte symbols subset includes U2610 and U2611.
Caller font directories are the supported optional-font route. No optional
font-pack crate, distributed pack, automatic fetch or runtime dependency is
introduced.

**Depends on**: F-X195.
**Test gate**: regression. Reproduce each missing operation or reported defect
through the installed public API on the claimed Base before implementation.
Exercise all Issue313 acceptance criteria through save/reopen, native
rendering where applicable, malformed/atomic refusal controls and preserved
unmodelled XML. Python surfaces require accurate stubs, strict typing and
stubtest. CLI surfaces require help/reference and existing integration tests.
Use deterministic fonts and pinned native oracles for output claims. Record
Google Docs/Slides import compatibility as best effort, never a CI guarantee.
Reuse prerequisite evidence for shared fixes and test the integrated behavior.
Require scoped verification and independent zero-defect, zero-smell review.

### F-X191, Ignore namespace declarations in numbering reader completeness (S)

Resolve the native reader false positive contributed by Pedro Assumpcao
(`pedroassumpcao`) through [PR293](https://github.com/tensorbee/rdocx/pull/293)
at head `fd112a7ac3333709f62746b7065c5cc1b4be0eed`. A namespace declaration
alone on a numbering instance, abstract definition or level does not make
`Document::numbering_level().has_unmodeled_properties` true. Retain all
namespace declarations and producer XML, while actual unknown attributes and
extra children remain flagged. Preserve the existing narrower reader fact
and richer numbering authoring completeness contracts. Adopt only the native
reader correction and focused tests, not contributor archive sizes or the
archive-platform override. Run in an exclusive implementation wave before
F-X189 release preparation. Issue264 remains excluded and Issue281 remains
open roadmap work.
**Depends on**: none.
**Test gate**: regression.
`numbering_level_namespace_declarations_do_not_report_unmodeled_properties`
fails through the existing native API on the exact claimed Base, then passes
all twelve owner/declaration combinations, retained namespace and producer
payload checks, real foreign attributes, rebound aliases, raw children and
save/reopen controls. All49 hash entries remain unchanged. Record actual
current package evidence and contributor provenance before completion.

### F-X189, Prepare Word 0.16.0 and PowerPoint 0.14.0 families (L)

Prepare the exact seven-package Word family and Python distribution at 0.16.0,
and the exact fifteen-package shared OOXML and PowerPoint family and Python
distribution at 0.14.0. The user approved both new versions and workflow
records after confirming that the previous unified releases are published.
Update current version carriers, internal pins, lockfile, policy assertions,
README examples and measured archives without altering historical tags or
release records. Derive separate reviewed family notes and authenticated
contributor inventories from the complete range since each previous tag,
including S89 and S90 accepted work. Exclude Issue264 and retain Issue281's
open roadmap disposition. The prepared source preserves unpublished binding and
WASM carriers, external tool versions and immutable historical release records.
The local worker completion proves preparation only. Final integrated full
verification, sprint review and hosted build-only artifacts precede close,
with separate family publication approvals afterward. Require current local package and binding evidence,
then the final reviewed sprint's hosted build-only rehearsal before close.
Publication follows sprint close through separate exact-SHA approvals under
`/release`, shared family first where the Word dependency graph requires it.
**Depends on**: F-278, F-279, F-280, F-281, F-282, F-X179, F-X180, F-X181, F-X182, F-X183, F-X184, F-X185, F-X186, F-X187, F-X188, F-X190, F-X191.
**Test gate**: release regression. `s90_release_families_match_reviewed_versions`
in the existing workflow test module checks both exact family allowlists,
version carriers and rendered notes. Actual22-package patched publication dry
runs, archive bounds and clean installed Python3.9/3.12 runtime and typing
evidence pass without publication. The integrated hash baseline is unchanged
by release preparation. Hosted evidence binds the final reviewed sprint SHA.

### F-X182, Honor direct table alignment (M)

Resolve every reported variant of [Issue 277](https://github.com/tensorbee/rdocx/issues/277), reported by `hadim`, through PR 279 at `93749ddce266103b62a61e78c3b8a6b692a94646`.
Direct table jc overrides table-style alignment, including left, center,
right, start and end. Retain authored indentation rules and preserve source
XML. Nested and bidi controls distinguish existing placement semantics.
**Depends on**: none.
**Test gate**: regression. Source-built reported variants match fresh pinned
Word relative positions and survive unrelated edits and reopen. Prove the
failure before implementation. Deterministic PNG/PDF hash deltas are declared,
separately attributed and independently reviewed, with unchanged source XML.
Record reporter provenance and full acceptance for sprint close.

### F-X183, Correct table margins and legacy positioning (M)

Resolve every reported variant of [Issue 276](https://github.com/tensorbee/rdocx/issues/276) and [Issue 278](https://github.com/tensorbee/rdocx/issues/278), reported by `hadim`, through PR 280 at `795b29d78d5c2ca49c1b414c9818de201fe36b4e`, stacked on PR 279.
Absent side margins resolve to zero consistently in measurement and layout.
Retain authored and inherited margins, with the separately qualified built-in
TableNormal native behavior and effects-only default fallback.
Pre-15 and absent compatibility modes position eligible top-level tables
using the measured first-cell left margin and resolved indent context. Preserve modern,
centered and nested placement, and distinguish bidi and floating contexts.
**Depends on**: F-X182.
**Test gate**: regression. Source-built reported variants match fresh pinned
Word relative positions and survive unrelated edits and reopen. Prove the
failure before implementation. Deterministic PNG/PDF hash deltas are declared,
separately attributed and independently reviewed, with unchanged source XML.
Record reporter provenance and full acceptance for sprint close.

### F-X180, Correct cell nil and none border precedence (S)

Adopt [PR 274](https://github.com/tensorbee/rdocx/pull/274) from `hadim`,
reviewed at `59d9de9426233da389369ee10f5c8bd32ca8f75c`, against every
criterion of [Issue 272](https://github.com/tensorbee/rdocx/issues/272).
A cell `nil` removes its edge on the outer boundary as on the interior.
A cell `none` is unset for layout and inherits the corresponding table edge.
Both direct table borders and style-derived borders follow the same rule in
painting and border bands. Preserve the distinct source tokens on save.
**Depends on**: none.
**Test gate**: regression. The seven reported direct and Table Grid variants,
including a single unmodified corner and first-row top suppression, match
pinned Word line sets. The contributed gate fails before the correction.
The deterministic dense-form golden changes only the identified top segment,
with unchanged row geometry. All 49 hash-harness entries remain unchanged.
Record contributor provenance and complete issue acceptance for sprint close.

### F-X181, Ignore page and column breaks inside table cells (S)

Adopt [PR 275](https://github.com/tensorbee/rdocx/pull/275) from `hadim`,
reviewed at `5ea2f5710d4bb13d0182bd74417fa5ca58522984`, against every
criterion of [Issue 273](https://github.com/tensorbee/rdocx/issues/273).
Inside table cells, including nested tables, page and column run breaks
produce no page transition, line break or space. Text remains on one line and
row height matches the input without the break. Ordinary line breaks remain
line breaks and body page breaks still advance the page. Field-result control
characters interpreted as page and column breaks follow the same cell rule.
**Depends on**: none.
**Test gate**: regression. Leading and inline page and column breaks in ordinary
and nested cells match pinned Word text positions and no-break row geometry.
Line-break and body page-break controls retain their existing behavior.
The contributed gate fails before the correction. Source XML survives reopen,
and all 49 hash-harness entries remain unchanged. Record contributor provenance
and complete issue acceptance for sprint close.

### F-X179, Correct multi-paragraph comment threads from PR 271 (S)

Adopt [PR 271](https://github.com/tensorbee/rdocx/pull/271) from `hadim`,
reviewed at `e22641a8f20a1c31d905a8c1b83171f548d2e230`, against every
acceptance criterion of [Issue 270](https://github.com/tensorbee/rdocx/issues/270).
Read and write thread and resolved metadata using each comment's last
paragraph id. Author one paragraph per newline through every existing comment
entry point. Preserve legacy parent links, unrelated producer XML and fragment
thread closure. Leave Issue 264 and F-X178 untouched.
**Depends on**: none.
**Test gate**: regression. Last-paragraph reading, reply and resolution XML,
multiline save and reopen, single-paragraph controls, missing ids, fragment
closure and removal all pass. The contributed gate fails before the fix.
All 49 hash entries remain unchanged. Record acceptance and contributor
provenance for GitHub reconciliation through sprint close.

### F-X178, Clearable direct run formatting setters (S)

Resolve Issue364 using the existing clearable-setter contract. The delivered
formatting providers cover double strike, caps, vertical alignment, spacing
and hidden. Implement only the remaining width-scale and position `_value`
setters taking `Option`, matching `set_bold_value`. Preserve the one-way
setters. Rust facade scope and any binding parity are confirmed in design.
Issue264 remains an open requirements discussion, with no broader Styles
implementation implied by this repair.
**Depends on**: F-X200.
**Test gate**: unit and round trip. Each property writes its explicit value,
removes only its own element on `None`, and adds no `w:rPr` when absent.
Retain explicit-false controls for boolean setters. Values survive save and
reopen, with all existing deterministic hashes unchanged.

### F-X168, Current issue and contribution closure evidence (M)

Reconcile the eight open issues and 31 open PRs from the 2 October GitHub snapshot
and Issue 264 plus draft PR 265 from the 3 October refresh
against their full criteria and the integrated S76 to S84 result. Record
contributor comments and manual viewer checks. After the reviewed sprint is
merged to main through `/close-sprint`, close every issue and PR only with
its complete acceptance and contributor disposition evidence. Issue 158
closes last after every child criterion passes.
**Depends on**: F-X149, F-X158, F-X160 through F-X167, F-X169, F-X170.
**Test gate**: integration. Every issue criterion and PR disposition has a
prepared evidence link or an explicit final integrated check. Complete the
remaining full verification and sprint review at the S84 boundary. After
`/close-sprint` merges that result to main, close all nine issues and 32 PRs
with links to the verified evidence.
PR 265's section-selection code overlaps the completed F-X162. Adopt its
distinct multipage mixed-orientation table and content-control regression on
the integrated implementation before recording a superseded PR disposition.

### F-X169, Reconcile live contributions and open issue contracts (L)

Audit the 31 open PRs and eight open issues from the 2 October GitHub intake
against integrated main. Classify each older PR as patch-equivalent, requiring
incremental replay, or needing a contributor rebase. Record the current stack
order, overlapping files, review state, latest head CI and issue coverage.
Keep open issues and PRs open until their full integrated acceptance evidence
and contributor disposition are recorded. This is a planning and evidence
story, with no source changes or baseline update.
**Depends on**: F-X160.
**Test gate**: integration. Every open PR and issue has a current disposition,
every stacked dependency has an order, and the sprint plan agrees with the
backlog and live GitHub inventory.

### F-X021, The hash harness should cover PDF output (M)
The output-stability harness records `page1.png` and three `word/*.xml` parts
for each of the seven samples, and no PDF. PDF is a first-class output of this
workspace, produced by a different code path from the PNG: `oxml-pdf` writes
glyph positions, embedded font subsets and compressed streams, none of which the
rasterised PNG exercises. That path can therefore drift with no gate noticing.

F-X020 demonstrated the gap rather than theorised it. A routine
semver-compatible dependency refresh changed all seven sample PDFs while every
PNG stayed byte-identical and the harness reported 28 of 28. The change was
benign, and it was found by hand rather than by the gate that exists to find it.

Recording a PDF byte hash directly would be brittle, since a PDF carries a
creation date and object ordering that need not be stable. The story therefore
decides what a stable PDF fingerprint is, likely extracted text plus page
geometry plus glyph positions, before recording one.
**Depends on**: none.
**Test gate**: regression. A deliberate change to the PDF writer moves the new
entries and leaves the PNG entries untouched, and a re-run with no change
reproduces every entry exactly.

### F-X020, Refresh the dependency lockfile (S)
Every semver-compatible dependency update outstanding at the start of the sprint
is taken, and its effect on rendered output is measured rather than assumed.
Sixteen updates are pending and none is a security fix: `cargo audit` reports
zero vulnerabilities across 152 dependencies and `cargo deny check advisories`
passes. Two of the sixteen, `font-types` and `zune-core`, sit in the font and
image decoding path, which is why the hash harness is this story's real gate
rather than a formality.

The `ttf-parser` unmaintained advisory, RUSTSEC-2026-0192, is unaffected. It is
allowlisted in `deny.toml` with a documented reason, and clearing it needs the
`fontdb` to `fontique` swap rather than a lockfile refresh.
**Test gate**: the full workspace suite and the hash harness. A delta is
expected only if a font or image dependency moved rendering, and any delta names
the dependency that caused it and is reviewed before the baseline is re-recorded.
A delta traced to no dependency in the rendering path blocks the story.

### F-X019, Paragraph-relative drawings in later blocks should wrap (M)
Text flows around a wrapping drawing anchored to a later paragraph even when
that drawing is positioned relative to its own paragraph rather than to the
page or a margin. F-X016 looks ahead only for absolutely framed drawings,
because a paragraph-relative one has no position until its own paragraph is
placed, and resolving that needs the paginator to run twice. No sample or corpus
document hits the gap today.
**Depends on**: F-X016.
**Test gate**: regression. A paragraph-relative wrapping drawing anchored to a
later paragraph pushes earlier text aside, and a document with no such drawing
paginates in a single pass exactly as before.

### F-X018, Unknown enumerated values should not fail a document open (M)
Nine value parsers in `rdocx-oxml/src/shared.rs` and `styles.rs` return an error
for any string they do not enumerate, and several are reached through `?` from
paragraph, table and numbering property parsing. A document using a
spec-valid value the model does not yet list therefore fails to open rather
than losing one property. F-X014 fixes the three kashida values because they
were reachable from a real contribution. This story decides the general rule,
which is that an unmodelled enumerated value falls back to the element's default
and the surrounding properties survive.
**Depends on**: F-X014.
**Test gate**: regression. A document carrying an unmodelled value for each of
the nine enumerations opens, keeps every sibling property, and renders with the
default for the unmodelled one.

### F-X015, Anchored drawing wrap and alignment model (M)
`CT_Anchor` carries the wrap mode, the four text-distance attributes and the
optional horizontal and vertical alignment children, and `AnchoredDrawing`
carries them into the layout model. `wrapSquare` and `wrapTopAndBottom` parse to
distinct wrap modes rather than collapsing into `None`, which is what the
currently parsed-but-unread `WrapType` does today. `distT`, `distB`, `distL` and
`distR` round-trip through the serialiser. A `positionH` or `positionV` that
names an alignment records that alignment alongside its offset. Placement and
rendering are deliberately unchanged, so this story adds only the model surface
that F-X016 consumes.
**Test gate**: round-trip. Wrap modes, the four distances and both alignment
axes survive a parse and serialise cycle, including a prefix-tolerant read. The
hash harness is unchanged, which is what proves the story is model-only.

### F-X016, Floating drawing placement and text wrapping (L)
An anchored drawing whose position names an alignment resolves against its
`relativeFrom` frame by that alignment rather than by a zero offset. Body text
flows around a `wrapSquare` drawing, reserving the frame width plus the relevant
text distance on the lines the drawing spans, and clears a `wrapTopAndBottom`
drawing by starting below it. Reserved width is taken from the drawing frame and
its `distL` or `distR`, not from a scan of image pixels, since pixel extents
describe `wrapTight` and `wrapThrough` rather than `wrapSquare`. Line breaking
gains a per-line width reservation that the paginator can vary once it knows
where on the page the paragraph landed.
**Depends on**: F-X015.
**Test gate**: golden. A paragraph beside a left-aligned square-wrapped drawing
breaks its lines at the reserved width, a right-aligned one reserves from the
line end, and a top-and-bottom drawing pushes the following text below its
bottom edge plus `distB`. Unwrapped and `wrapNone` drawings lay out exactly as
before, which the hash harness proves by leaving every baseline without a
wrapped drawing unchanged.

### F-X211, Complete Python script compatibility and safe XML access (L)

Resolve the uncovered acceptance in [Issue316](https://github.com/tensorbee/rdocx/issues/316),
part of Issue314. Keep the existing17 python-docx and7 python-pptx examples
as a subset of roughly100 idiomatic short first-draft scripts spanning
Issues303 through313. Each checks the saved file. Print per-area unmodified
correct-file success rates in CI and record the final integrated rates.
Failures receive a fix under their owning story or a deliberate divergence
whose error names the supported call.

Expose validated element.xml read and element.replace_xml(str) for paragraphs,
runs, tables, cells, section properties, shapes, text bodies, slides, layouts
and masters. Reject wrong qualified element types and invalid ownership,
relationships or schema order atomically. Preserve opaque XML and package
relationships. Extend stable handles across supported structural edits,
including Word hyperlink insertion/removal and table grid changes in both
bindings. When survival cannot be proved, name the invalidating call in the
error. Existing F-X194 and F-X206 own their already requested stability fixes.

Audit accepted ignored options, invalid units and inconsistent OOXML. Known
caller-font, internal-link and section repairs stay with F-X195, F-X202 and
F-X201. Add a public regression for each case and actionable errors for
differently spelled upstream calls. Do not implement those fixes twice.

Also resolve [Issue331](https://github.com/tensorbee/rdocx/issues/331) at the
shared native parser boundary. Accept up to256 nested qualified Word content
controls and reject deeper inputs with a recoverable named-limit error,
including native document open and atomic raw XML replacement. Preserve
opaque foreign XML, retain existing recursion budgets across owner changes
and prove accepted traversal/save/drop on normal consumer stacks. Dedicated
257/5000-depth refusal controls do not change the frozen corpus denominator.

**Depends on**: F-X200 through F-X210 for final corpus acceptance, with
source and prerequisite capability edges refined in the detailed design.
**Test gate**: regression. Installed isolated bindings run the full corpus
and assert saved package structure. All requested element kinds round-trip
opaque content and refuse wrong types atomically. Handles survive supported
edits, unsupported invalidations name the triggering operation, and each
silent failure has a failing-before/fixed-after public control.

#### Delivery children

F-X211 retains the complete issue acceptance and closes only after F-X211a,
F-X211b, F-X211c and F-X211d are completed. Splitting does not add issue scope or waive
any existing source, preservation, parser, lifetime or corpus requirement.
The original approved parent plan remains the shared acceptance contract.

#### S91 PR317 reconciliation

PR317 at head3d056f46e97e9cc1caf2969b5096eeb6775a5fa0 closes Issues295,
298,299,300 and301. Existing F-X194/F-X196/F-X197/F-X198 remain their
implementation owners. Cell tcPr anchor is F-X206, while successful paired
replacement is reusable input for F-X202 beyond F-X198 safety.
Review its42-file diff and uncovered criteria before source reuse. Additional
native accessibility behavior is not authorized merely by its contributor
hash-baseline record. Keep independent labelled behavior review and derive
all archive/baseline evidence from actual accepted source.

### F-X211a, Word checked XML owners and resource admission (L)

Complete the five Word element cases through concrete checked native physical
owners and installed public bindings. Require actual source namespace closure,
introduced property and identifier admission, owner-local causal retirement,
exact opaque preservation and equivalent no-ops. Resource admission and
ordinary-stack parse, clone, save, reopen and drop retain inclusive
weighted256 control/text-box and32 table boundaries. The Word implementation
supplies eager current-owner publication, property-child retirement and
source-qualified regression assertions. Final cross-family scripts and shared
compatibility residuals remain owned by F-X211c.

**Depends on**: F-X200, F-X201, F-X202, F-X206, F-X210, F-X222.
**Test gate**: regression. Five installed Word XML cases, bounded native and
consumer-stack parser lifecycle, saved/reopened ownership and atomic failure
controls, plus all applicable original parent scoped risk riders.

### F-X211b, PowerPoint checked XML owners (L)

Nine PowerPoint element cases use actual slide, layout and master owners,
checked native operations and installed public bindings. The five captured
shape variants retain their kind. Qualified roots, schema order and actual
relationship target/type checks precede candidate publication. Standalone XML
retains inherited opaque namespaces. Selected logical owners survive checked
replacement while unsafe property, body, paragraph and run descendants retire.
No-op, refusal and allocation failure preserve package bytes and live tokens.
Shared parser and token prerequisites are serialized by root. Final cross-family
script and causal-error reconciliation remains owned by F-X211c.

**Depends on**: F-X194, F-X200, F-X206, F-X209, F-X210, F-X214.
**Test gate**: regression. Nine installed PowerPoint XML cases, shape variants,
qualified ownership, saved/reopened bytes and atomic relationship/type/order
refusal, plus all applicable original parent scoped risk riders.

### F-X211c, Integrated Python compatibility and causal errors (L)

Compose both checked XML families with completed providers. Resolve shared
lifetime, invalid units, ignored options and actionable error residuals once
under their actual owner. Preserve the complete frozen100 bodies and their
Word49/PowerPoint51 allocation, Base17/100 evidence and honest per-area rates.
Qualify source-built paired bindings, saved files, the complete lifetime
contract and candidate-bound CI reporting. Bounded aliases reuse checked
native providers, and causal errors retain their first public invalidator.
Unknown explicit symbol diagnostics use the actual Word and PowerPoint
accepted-layout consumers, preserving original codes and physical-face
precedence without retaining probe history.
Table rows and columns collections retain their physical ancestor authority
through supported topology edits, while affected indexed members retire with
the first public cause. Both-axis controls retain save/reopen, refusal and
parent-removal obligations.

Named reviewed non-successes remain in the denominator without correct-file
credit. No corpus rewriting or provider duplication.

**Depends on**: F-X211a, F-X211b, F-X200 through F-X210, F-X215, F-X217,
F-X218, F-X220, F-X211d for final integrated capability acceptance.
**Test gate**: regression. Installed isolated bindings execute the immutable100
and saved-file assertions, actual per-area rates and named causal invalidation
errors, with all remaining parent native, render, publication and risk gates.

### F-X211d, Repair Word compatibility owners and aliases (L)

Resolve the Word failures exposed by the actual unchanged first100 candidate:
checked table/cell/section XML retains exact opaque attributes and adjacent
children, held sections and paragraphs survive supported header/note/equation
publication, section margin aliases consume canonical units, Cell.merge uses
checked physical grid ownership with atomic refusal for removed opaque cell
properties and borders, and the requested canonical built-in table style is
defined lazily before use without changing the default factory. Transfer the four reviewed Word binding/test
carriers from c once, without reimplementing them. All original parent
acceptance, conservative Run retirement, manual/foreign refusal, atomicity,
source preservation and frozen100 identities remain unchanged.

**Depends on**: F-X211a, F-X200, F-X201, F-X202, F-X203.
**Test gate**: regression. Current Word opaque-owner and alias/survival
regressions fail on the actual retained candidate and pass after repair, with
saved/reopened/source-qualified facts and all applicable parent scoped riders.
Final complete immutable100 qualification remains owned by c.

### F-X212, Align native accessibility with visible paragraph content (M)

Native `Document::paragraph_visibility` returns final displayed-content flags
in recursive facade paragraph order from one unpublished current-source
candidate. The shared qualified scanner validates physical owners and admitted
typed slots, including the first expanded content-control slot. Native audit
uses direct body paragraphs only, resets the streak for every other body item,
and preserves metadata, image-alt and heading findings. Source construction
or classification failure adds one indeterminate Warning and skips empty
streak findings instead of fabricating flags.

Accepted pictures, drawings, objects, symbols, tabs, breaks, note references,
equations and complete displayed field results interrupt empty streaks.
Parser-owned simple and complex results preserve accepted nontext, nested
owner identity, namespace provenance and current-cache consistency. Deleted
results, opaque producer hints, foreign lookalikes, properties, loose field
markers or instructions and soft hyphens alone do not prove visibility.
CLI validation shares the classifier and recursive inventory, with explicit
complete-field display and indeterminate-error handling. All operations
preserve live source, package bytes and unmodelled XML.

**Depends on**: F-X196.
**Test gate**: regression. Public picture, namespace, field/cache, deleted,
opaque, duplicate-slot, current-edit and failure controls distinguish genuine
empty paragraphs across native and CLI consumers. Nested child mutation,
refresh and save/reopen retain owner identity and bounded graph work.
Deterministic attribution permits only the three feature_showcase XML and PDF
bytes/pages keys, with 46 unchanged entries. Audit-only reversal must recover
all original 49 entries, prove exactly the issue-count and removed-finding
XML effects, and restore accepted source. Expected deltas require independent
review and a separate labelled behavior commit. Contributor baselines are not
accepted evidence.

## Rolling contribution reconciliation, 2026-10-09

PR [319](https://github.com/tensorbee/rdocx/pull/319), immutable head
`9a36bc966d1e12e4e9e2f38b777889bd687c5dd9`, closes Issue313 and attaches
to existing F-X210. Caller fonts and variable instances remain F-X195 and
PR315. Its proposed four modified static Gelasio faces and new Noto Sans
Symbols2 subset differ from the explicitly approved eight-file inventory.
Capture and assess their sources, license terms, metrics, glyph mappings,
italic selection and diagnostic lifecycle before selecting any contribution.
The existing asset approval does not authorize that different inventory.
Its twelve claimed rendering deltas are contribution evidence, not accepted
local baselines. Root retains exclusive baseline ownership.

PR [320](https://github.com/tensorbee/rdocx/pull/320), immutable head
`252acccbba9adab9264cfb109c4b1d720ed79d4a`, closes Issue303 and attaches
to existing F-X200. Its colours remain F-X197. Assess its tri-state setters,
tab ownership and enums, defaults preservation, list helpers and installed
binding behavior against the full approved contract before reuse. Its body
explicitly leaves native shared numbering counters unchanged.

Issue [321](https://github.com/tensorbee/rdocx/issues/321) therefore maps to
that same F-X200, which already owns the native shared-definition counter
change and its authenticated Word evidence. It adds no duplicate F-ID or
second implementation. Its explicit two-instance continuation, first-use
startOverride and sub-level restart criteria are covered by the same native
state contract and require local regressions and explained sample changes.
F-283 retains its F-X200 completion prerequisite. Do not close Issue303 or
Issue321 based only on the contributor's narrower binding patch.

The refreshed intake contains seven open PRs and23 open issues. Issues264
and281 remain excluded. Contributor test, measurement and baseline claims
never substitute for local verification.

## Next rolling refresh, 2026-10-09

PR [322](https://github.com/tensorbee/rdocx/pull/322), immutable head
`6b5e2e352047357299d1f366f807f4661037430e`, closes Issue305 and attaches
to existing F-X202. Its table grid edits, pictures, links and handle policy
are contribution input for the full existing contract. Its explicit nested
table exclusions and main-document-only picture inventory do not satisfy
all qualified owners automatically. Indentation remains F-X194. Successful
alternate-copy text replacement remains F-X202 after F-X198 safety, reusing
the separately captured PR317 slice. Stable-handle residuals remain F-X211.
No new F-ID is created, and contributor gates are not local evidence.

PR318 advanced from the retained assessed b1aa842 head to
`bfdd6ab732e8c0003ea8c6110e3c891fb098d5b3`. The immutable comparison shows
one new commit changing only the PowerPoint chart artifact SHA in a Word
native test. Complete changed source, Git OID/bytes/SHA and refreshed reviews
are captured independently. Keep the prior assessment, with this addition
attached to F-X205's template acceptance. Measure the actual locally authored
artifact after adopting approved geometry. Do not copy the contributor's
expected hash or rewrite immutable cross-viewer acceptance evidence.

This refresh has eight open PRs and23 open issues, with all scope linked to
existing owners. Issues264 and281 remain excluded.

### F-X213, Preserve TOC entry boundary paragraphs during rebuild

**Size**: M
**Depends on**: F-279
**Test gate**: regression

Resolve Issue340 and assess PR341 at immutable15e799e891cfab6a65d988f621e5081bfc27c1a6.
When a TOC begin/separator occupies its first entry and its end occupies its
last entry, rebuild keeps those markers in the actual first and last rebuilt
entries without adding empty entry paragraphs. Support a single-paragraph
TOC, changed entry counts and zero-entry rebuild followed by another rebuild.
Retain existing marker-only boundary behavior, source instruction, field
identity, paragraph properties, namespace closures and unrelated opaque XML.
Apply namespace URI ownership, preserve unknown paragraph attributes/children
verbatim, and remove started/ended style nodes as complete owned elements.
One-to-many expansion retains paragraph-local namespace closure on the moved
end run and every suffix sibling. Multi-paragraph empty rebuild removes all
obsolete entry styles while retaining protected owner properties, then accepts
a later positive rebuild. Duplicate or malformed owned properties refuse
without mutation. A rejected unsupported boundary publishes no package or
handle change.
Reuse the contributor source and tests once, correcting preservation gaps.
Native and installed Python regressions, repeated save/reopen, deterministic
layout and attributed hash checks must pass. This bounded repair remains S91
while the complete F-283 navigation contract stays parked at S95.2.

### F-X214, Bound recursive PowerPoint parsing and traversal

**Size**: L
**Depends on**: none
**Test gate**: regression

Resolve Issue344 with the public shared nesting limit32. The first recognized owner counts as1, depth33 is a checked refusal, and opaque XML cannot supply condition metadata or grow the selected namespace stack. One shared nesting limit covers group, AlternateContent and timing cycles. Parse each subtree once with linear work. CLI and Python return a named checked error past the limit without abort. Parsed and authored trees at the limit extract text and render safely, including layout and renderer walkers. Release tests prove each cycle at and beyond the limit, and at-limit open, extract and render complete in well under one second.

### F-X215, Create charts in Python and replace existing chart data

**Size**: L
**Depends on**: F-X197, F-X206
**Test gate**: regression

Both Python families expose native chart creation with concrete category and
shared-X data objects. Word returns a checked body paragraph and supports
same-document direct paragraph-relative insertion. PowerPoint returns the
owned graphic frame and exposes live unique-ID chart data, including nested
owners. Replacement stages caches, formulas and formula-owned workbook cells
together. Surviving series formatting, unselected workbook entries and shared
chart/workbook owners remain preserved through copy-on-write. Regression
acceptance covers bar/line authoring, replacement cardinalities, checked owner
and genuine returned-allocation refusals, exact no-op, installed typing,
qualified corpus cells, native viewer/Edit Data and data-specific renders.

### F-X216, Import complete slides and merge decks with source formatting

**Size**: L
**Depends on**: F-X206, F-X215
**Test gate**: regression

Resolve Issues347,348 and349 through checked all-slide or caller-ordered
selected import and deck merge. Preserve the destination-formatting default,
with opt-in source layout/master/theme inheritance and required global table
style and embedded-font closure. Copy chart/workbook/style/colour graphs,
embedded objects and previews, notes, classic and modern comments with full
author/person identities and required parent threads. Map selected or explicit
existing slide jumps, diagnose unmapped jumps and refuse unsupported internal
types before publication. Destination resources and source bytes remain intact.

Rust and Python expose checked insertion, optional selected section blocks,
ordered diagnostics and batch atomicity. Python preserves the old single-slide
return and adds explicit diagnostic and batch companions with all returned
objects allocated before publication. CLI import uses one-based selection and
insertion, caller order and a separate atomic output protecting both inputs.
Regression, installed, corpus and actual repair-free native open/save/reopen
plus source-format font/colour/geometry render acceptance are required. No
helper result, source hash or prospective feature state substitutes for them.

### F-X217, Import HTML and Markdown through public Word surfaces

**Size**: L
**Depends on**: F-X200, F-X203
**Test gate**: regression

Resolve Issues350 and351 captured at2026-10-11 18:56UTC. Expose existing HTML creation, file import and paragraph-relative insertion in Python, and HTML-to-DOCX CLI with diagnostics and stubs. Implement CommonMark plus GitHub tables creation in Rust, Python and CLI with headings, body paragraphs, emphasis, strong, code, strikethrough, nested numbering, tables, hyperlinks, inline pictures, quotes and code-block styles. Optional template import retains styles, headers and footers. Dropped constructs produce immutable ordered diagnostics. Paragraph-relative insertion validates physical owners and stages diagnostic allocation before publication. CLI local resources stay bounded to the input directory and output is atomic. Per-construct and supported Markdown-to-DOCX-to-Markdown controls, HTML structure/styles in installed Python and CLI, and repair-free native Word open/save/normal-reopen/render of the combined and template inputs are mandatory.

### F-X218, Export presentations as semantic HTML and Markdown

**Size**: L
**Depends on**: F-X205, F-X206
**Test gate**: regression, `fx218_installed_and_cli_semantic_exports` with native semantic/corpus controls, independent HTML/CommonMark validators, native PowerPoint source authority, fresh installed typing/stub checks and atomic publication

Resolve Issues352 and353 captured at2026-10-11 18:56UTC. Rust, Python and CLI export one title-headed section per slide in existing outline reading order. Preserve paragraph levels and emphasis, links, semantic tables, picture alt text and embedded or adjacent image assets. Include notes and skip hidden slides when requested. Markdown uses nested lists and pipe tables. HTML uses semantic sections and tables and validates as HTML. Corpus expected-output comparisons cover every construct and option. This is semantic text export, with no pixel-exact promise.

Detached results carry text, owned assets and ordered diagnostics. Python string methods reject detached image mode, while export companions and save methods preserve assets. CLI semantic flags reject rendering options. Complete-body image validation uses the crate-private native validator and bounded existing workspace decoder dependencies even without render/default-template features. Native PowerPoint source semantics and save/reopen establish source authority, while HTML and Markdown retain their own independent conformance gates.

### F-X219, Qualify full-range text watermark interoperability

**Scheduling**: S98 after the 2026-10-28 capacity reorganization. Originally carried unfinished from S95.11 to S96. No faithful shared
Word and pinned LibreOffice representation was established. Preserve the0.5-only
restriction and original failed endpoints. Reopen design before implementation.

**Size**: M
**Depends on**: F-X201
**Test gate**: regression

Restore the full zero-to-one opacity range for real DrawingML text watermark
authoring after the user-approved S91 temporary 0.5 restriction. Preserve
legacy VML behavior and qualified inactive source branches. Use a faithful
representation rather than reversing schema opacity operands, flattening
colour or converting text to pixels. Actual native Word and LibreOffice
open, render and reopen must show correct zero, intermediate and full-opacity
results. Own rendering, API getters, source ownership, strict replacement and
invalid-operation atomicity must agree. Retain S91's failed endpoint evidence
and remove the temporary named restriction only after these controls pass.


### F-X220, Embed fonts through both native and public package families

**Size**: L
**Depends on**: F-X195, F-X200, F-X205, F-X210
**Test gate**: regression

Resolve Issue360 with admitted PR361. Expose existing native Word font embedding, font records and face removal in Python/CLI, plus checked Word embedding settings. Add equivalent native/Python/CLI PowerPoint face embedding, listing/removal and flags, with actual embedded font parts/relationships and schema-ordered source-preserving font lists. Explicit caller authorization, exact license identity and valid bounded font input are required. Qualify PowerPoint-produced font format before writer bytes and real uninstalled regular/bold native PowerPoint font use. Native Word acceptance uses its documented one-font-per-name limit, retaining actual synthetic bold and native save changes as evidence. All four API face kinds and genuine own-renderer face selection remain required. F-X223 owns native Word multi-face interoperability in S95.11. Imported font graph preservation remains required independently. Unsupported compressed formats remain exact. Decode shared parts once, reject hostile lengths without huge allocation and preserve F195 caller override across render paths. Update existing consumer recipes and prepare concrete downstream skill guidance without falsely claiming an external submission. No new tracked font assets, product modules or dependencies are needed.

Current native and public contracts use checked source-owned transactions,
immutable snapshots and distinct caller/embedded tiers. Word checked listing
retains its compatible owned snapshot representation and reports actual stored
part facts through its indexed metadata reader. PowerPoint lists supported and
opaque stored formats explicitly and shares repeated decoded bodies. Python
binary inputs require real EOF. Both CLIs use licensed font commands and staged
outputs. The regression gate retains separate authentic producer/native-use,
installed, deterministic render, hostile-input and verified archive evidence.

### F-X221, Prepare Word 0.16.1 and PowerPoint 0.14.1 patch releases

**Size**: L
**Depends on**: F-X193, F-X194, F-X195, F-X196, F-X197, F-X198, F-X199, F-X200, F-X201, F-X202, F-X203, F-X204, F-X205, F-X206, F-X207, F-X208, F-X209, F-X210, F-X211, F-X212, F-X213, F-X214, F-X215, F-X216, F-X217, F-X218, F-X220, F-X222
**Test gate**: release regression

Prepare matching patch Rust/CLI/Python families after every included S91 repair completes. Update exact stable seven-package Word family to0.16.1 and exact fifteen-package shared/PowerPoint family to0.14.1, with corresponding binding projects, internal pins/lock and meaningful authenticated family release notes. Use existing unified allowlists and release pipeline. Build-only manual rehearsal emits both families across six CLI targets, while each pushed release tag selects one family. Archive validation checks ordered member count and uniqueness before constructing ZIP or TAR member dictionaries, preserving exact binary, README and licence payload checks. Qualify current-source archives below10MiB, exact installed wheel/metadata/runtime/typing on Python3.9/3.12, both WASM graphs and reviewed-SHA build-only hosted artifacts. Current registry/tag facts are checked, then rechecked at release. Shared/PowerPoint publishes before Word consumes it. Preparation does not publish. Final integrated verification/review and close precede publication from the exact reviewed main SHA under the user's explicit corrected patch publication authority. Actual roles, publisher configuration and final assets remain mandatory. Final addressed issue and PR reconciliation follows successful publication. Bibliography, navigation, full-range watermark and standalone authoring remain S92, and discussion264/281 stay open.

The complete binding CI suite prepares licensed independent font and synthetic-axis inputs from source. It retains all104 paint cases and the separate native-eight gate.

### F-X222, Restore linear Word story range inventory and empty owners

**Size**: M
**Depends on**: F-X203, F-X213
**Test gate**: regression

Resolve Issue362 and assess PR363 at immutable0b9a3cccc1b31bac7ec4108c923faa176b072c47. Build each story source once for complete range paragraph discovery, batch namespace scopes and scan each owner/control from its owned excerpt. Preserve physical identities, order, de-duplication, exact namespace-complete paragraph output, comment replay and text-box cache coordinates. Reuse one paragraph inventory for evaluator range pairing and bookmark name counts, retaining independent failure behavior. Valid self-closing story owners contribute zero paragraphs and do not break comments or page-field updates. Qualify actual large-table source-build counts, old/new semantic and byte equivalence across every story family, hostile ownership/offset refusals and measured release-mode scaling through native, installed Python and CLI field/TOC paths. Existing successful output and49 hashes remain unchanged. Empty-owner support is a separately labelled behavior repair. Complete inventory counters and evaluator reuse cover one owned source per operation. Independent range pairing and bookmark-name failures retain existing fallback behavior. Report doubled TOC costs and remaining per-bookmark and single-location scans separately from complete-inventory performance. Do not copy donor archive measurements.

### F-X223, Qualify native Word embedded multi-face interoperability

**Size**: M
**Depends on**: F-X220
**Test gate**: differential

Investigate native Word use of distinct embedded regular, bold, italic and bold-italic faces for an uninstalled family against the documented MS-OE376 one-font-per-name boundary. Preserve F-X220 API and renderer contracts. Require exact prepared font glyph and metric proof before and after native save and normal reopen, absent host installation, fresh family/key controls and recorded native normalization. A workaround must preserve document semantics and source ownership. Do not claim synthetic bold is genuine bold or rewrite family names without an approved design. This interoperability work belongs to S95.11. The bounded comparison includes proper embedBold-only with no embedRegular, authentic paired and four-role inputs, and sensitivity cases whose native outcomes are observed rather than predetermined. The historical regular-slot bold-body result does not replace the bold-slot discriminator. Genuine face attribution joins complete glyph/metric/paint evidence with actual host/source availability, source role graphs and native normalization. The concrete method is defined in HLD12. Preparation does not grant native acceptance, and a demonstrated native limit requires explicit acceptance disposition. The accepted outcome documents Word16.114 build26101123: proper Bold-only selection is genuine across initial, saved and reopened phases, while paired Italic uses Regular glyphs with synthetic slant and native save empties its Italic part. Fourteen unsupported PDF observations retain no face verdict. This completes the bounded investigation with an explicitly accepted native limitation, without claiming broader multi-face support or changing the package, API or own-renderer contracts.

### F-X224, Repair hosted release tool and stack routing

**Size**: M
**Depends on**: F-X221
**Test gate**: regression

Supply exact source-qualified HarfBuzz14.4.0 to every native consumer, retain the approved eight MiB native animation-test stack and accept exactly one annotated integer or single-fraction sprint tag at current main. Preserve all existing source, oracle, metadata, package, full-suite and publication checks. Requalify the still-unpublished Word0.16.1 and shared/PowerPoint0.14.1 families after the private parser repair, with actual clean-source builds, installed tests, complete hosted CI and exact-SHA build-only rehearsal. Do not move existing tags, reopen contributor intake or treat historical execution as current changed-source evidence.

### F-X225, Keep DrawingML text-style parsing within the default WASM stack

**Size**: M
**Depends on**: F-X214, F-X221
**Test gate**: regression
**Spec**: HLD04 package preservation, HLD06 shape tree and preservation, HLD10 WASM facade, HLD15 pinned WASM runtime.

Replace private inline list-style storage and avoid accumulated parser temporaries so the real PowerPoint WASM constructor and graph round-trip work within the existing1MiB stack. Preserve all public APIs and field types, XML namespace/opaque ownership, schema order, parser limits, deterministic outputs and versions. Prove the exact Node24.11.1 genuine Base failure and unchanged-test GREEN, a real populated caller, native getter/mutator/clone/serialization behavior, both WASM graphs and affected verified archives. No stack increase, new product file/module/dependency, new asset or public surface.


### F-X226, Release superseded relationships after checked PowerPoint XML edits

**Size**: M
**Depends on**: F-X211b, F-X215, F-X216
**Test gate**: regression
**Spec**: HLD04 checked PowerPoint XML transactions and targeted graph cleanup, HLD06 opaque preservation, HLD10 chart and owner authority.

Release only superseded known-role relationships owned by a checked XML edit after proving the complete actual owner no longer references them. Prune only targets made newly unreachable by this operation, preserving shared chart/workbook graphs, opaque references and unrelated producer orphans. Preserve debug save validation and atomic publication. Reproduce the original chart alias failure, then prove debug and optimized public behavior, exact sibling graph preservation and unchanged deterministic outputs. No new API, product file, dependency or contributor intake.

### F-X227, Execute the unchanged first-draft compatibility corpus in owner CI

**Size**: L
**Depends on**: F-X211, F-X221
**Test gate**: regression
**Spec**: HLD10 Python compatibility, HLD12 actual corpus qualification and CI, HLD15 pinned owner CI execution.

Deliver the original Issue316 and PR333 corpus-in-CI criterion, also included
by Issue314. Run all100 unchanged scripts with actual per-area correct-file
rates and complete source/artifact/input custody. Keep the17/7 documentation
subset, historical95/100, fixed denominator and five approved no-credit
non-successes distinct from new execution. Two missing native inputs need an
explicitly approved, independently qualified revision before use. A one-job
owner CI route must preserve private Office resources, require explicit
runner authority and demonstrate task-scoped admission or isolation. Retain
full hosted binding suites and debug save assertions. No new production API,
dependency, product file, font substitute or reopened contributor intake.

### F-X228, Qualify faster CI without weakening gates

**Size**: M
**Depends on**: none
**Test gate**: regression

Assess PR376 for faster CI with measured current-head results. Use dev opt-level1 for Test and MSRV and release-mode presentation corpus rendering. Narrow presentation routing only against actual Cargo and example dependency closure. Preserve debug assertions, overflow checks, existing binding opt-level2, owner-only dispatch controls, HarfBuzz14.4, animation stack setup, all suites and independent oracles. No donor timing claim counts as current evidence.


### F-X229, Repair comparison reconstruction correctness

**Size**: L
**Depends on**: F-X203
**Test gate**: regression

Resolve Issues368 through371 using the correctness subset of PR374. Support whole-paragraph hyperlink insertion and deletion, edits adjacent to tables, empty paragraph properties and trailing or line-break-only paragraph deletion. Accept-all and reject-all must reconstruct destination and source properties, relationships, tables and stories through save/reopen. Preserve opaque XML, atomic failure and bounded resources. Keep presentation grouping changes separate.


### F-X230, Group comparison changes for readable revisions

**Size**: M
**Depends on**: F-X229
**Test gate**: regression

Resolve Issue372 using the separately attributed grouping subset of PR374. Group word and character revisions for readable comparisons while preserving acceptance/rejection reconstruction. Do not cross fields, opaque XML, comments, bookmarks, hyperlinks or formatting boundaries. Review intentional output changes separately from the correctness repair and test mixed edits plus unchanged controls.


### F-X231, Preserve PowerPoint HTML import whitespace

**Size**: M
**Depends on**: F-X217
**Test gate**: regression

Assess advanced PR359 PowerPoint HTML import whitespace. Preserve spaces beside emphasis, repeated whitespace across span boundaries and NBSP through native and installed public entrypoints and save/reopen. Qualify the already equivalent Word changes with the advanced tests without duplicating implementation. Semantic HTML and Markdown export acceptance remains with F-X218. Report intentional deltas and unsupported input explicitly.


### F-X232, Render legal revisions and qualify checked XML repros

**Size**: L
**Depends on**: F-X201, F-X211a, F-X211d
**Test gate**: regression

Resolve Issue373 from PR375 uncovered slices. Add legal revision colouring and improved double underline without changing stored formatting. Include render settings in layout cache identity and keep native, CLI and Python parity. Review proposed public RevisionStyle fields and ParagraphBlock type changes for compatibility in design. Reuse existing checked-XML and namespace providers, qualifying the exact header/footer paragraph, run and ancestor-namespace repros. Require independent native paint evidence and separately attributed deterministic product and external raster deltas.


### F-X233, Repair paragraph border geometry

**Size**: M
**Depends on**: none
**Test gate**: regression

Qualify Issue366's paragraph borders using the original input when available. When it is unavailable, use the user-approved inferred15point sz120 and raw15 sz15 controls, retain the missing-original limitation and do not claim exact-original reproduction. Inspect saved w:sz and w:space and independently measure cropped geometry and paint. Existing size conversion already divides by eight, so distinguish width from clearance, clipping and joins before selecting a fix. Require save/reopen and independent native comparison. Never loosen raster thresholds to hide a delta.


### F-X234, Preserve supported LaTeX conversion structure

**Size**: M
**Depends on**: none
**Test gate**: regression

Resolve the conversion half of Issue365 for its exact supplied formula. Preserve pi, lim, to, infty and meaningful spacing with exact normalized OfficeMath structure and explicit loss diagnostics. Reuse existing fraction, radical and n-ary support. Retain bounded input and parser depth limits. Pin the actual independent Pandoc producer and retain the existing structural oracle contract. This is a bounded issue repair, not unrestricted TeX support.


### F-X235, Qualify equation layout against native Word

**Size**: L
**Depends on**: F-X234
**Test gate**: differential

Resolve the layout half of Issue365 after conversion completion. Qualify integral limits, fractions, radicals, scripts, baselines and glyph coverage for the exact formula. Retain the existing one-point geometry and declared150DPI SSIM contract. Pin the actual independent native Word producer for new fixtures and retain historical evidence identities. Deterministic font mode, save/reopen and reviewed product/raster changes are required.


### F-X236, Measure public setter inlining before changing policy

**Size**: S
**Depends on**: none
**Test gate**: regression

Resolve Issue367 through a real cross-crate non-LTO consumer benchmark and compiler evidence. Apply selective public-setter inline annotations only where measured benefit justifies them, or record an evidence-based disposition explaining no change. Preserve semantics, public API and resource bounds. Do not introduce a blanket inline policy or assert an unmeasured performance problem.


### F-X237, Restore linear Python table owner inventory

**Size**: L
**Depends on**: none
**Test gate**: regression

Resolve Issue378's v0.16.1 Python table open and edit regression. Batch qualified
physical cell inventory and index revision-route reconciliation without changing
owner authority, stale-handle causes, merged or nested cell identity, opaque
source preservation or atomic publication. Opening and one edit must perform
linear work in source cells and owner inventory. Qualify60,120 and240 cells and
the exact40-by6 fill with deterministic work counts and authenticated same-host
release0.16.0 timing comparison. Preserve no-table controls and full fresh Word
Python acceptance. A small additive hidden native batch API may serve the
existing cross-crate registry consumer. No new Python surface is required.

### F-X238, Restore python-docx Word names from the first-draft corpus

**Size**: L
**Depends on**: none
**Test gate**: regression

Resolve the Word half of Issue379. Every Word name the issue lists, including
`Document.add_section`, works as in python-docx 1.2.0 or fails with an error
that names the supported rdocx alternative. The three divergence scripts fail
with a message naming the supported way. The PR333 corpus runner at
`193819ca` runs each listed script unchanged and reports the results
separately from the F-X211 corpus. Wrap existing native behaviour. New document
semantics require a separate design.

### F-X239, python-pptx notes names and refusal of silent zero values

**Size**: M
**Depends on**: none
**Test gate**: regression

Resolve the PowerPoint half of Issue379 and its unit follow-up. Add
`Slide.has_notes_slide`, `notes_slide.notes_text_frame` and the
`MSO_THEME_COLOR_INDEX` alias. The five assignments that now save zero raise
before they change the document, and each message names the unit to use.

### F-X240, Python and CLI signing and signature verification

**Size**: M
**Depends on**: none
**Test gate**: regression

Resolve the signing half of Issue380. Python `sign` and `verify_signatures`
for documents and presentations, accepting DER and PEM keys and certificates,
and matching `sign` and `verify-signatures` CLI commands with a non-zero exit
for an invalid or partial signature. Published wheels and CLI builds enable
`digital-signatures` only after dependency, licence and size gates pass. A
test changes one signed part and sees verification name it.

### F-X241, Python and CLI form reading and filling

**Size**: M
**Depends on**: none
**Test gate**: regression

Resolve the form half of Issue380. Python content control and legacy form
field reading and filling by tag, alias or name, and `rdocx fill --values`.
A template with plain text, checkbox, drop-down and date controls plus a
legacy text field reads back its filled values after save and reopen through
both Python and the CLI.

### F-X242, Form control geometry and AcroForm field model

**Size**: L
**Depends on**: none
**Test gate**: regression

First of three Issue381 stories. Layout reports the page rectangle of every
content control and legacy form field. Each maps to an AcroForm text, button
or choice field with a unique name from its tag, alias or legacy name, a
tooltip from its alias or help text, and its current value without
placeholder text. No PDF output changes in this story.

### F-X243, Field appearance streams, full-font resources and conformance

**Size**: L
**Depends on**: F-X242
**Test gate**: differential

Write the F-X242 fields into the PDF behind an opt-in option. Every widget has
an appearance stream, the field font in `/DR` covers typed input beyond the
page subset, and tagged output places widgets under `/Form` structure
elements. `qpdf --json` lists the expected names, types, values and
rectangles, and the PDF/A and PDF/UA checks still pass with the option on.

### F-X244, Signature field, bindings and CLI option

**Size**: M
**Depends on**: F-X243
**Test gate**: regression

Close Issue381. A marked control becomes an empty `/Sig` field, and the option
reaches Rust, Python and `rdocx convert`. Output without the option is byte
identical to before. Signing the PDF in the library stays out of scope. The
manual Acrobat Reader and Preview fill and sign check is recorded as evidence.

### F-X245, Preserve chart data changes in Word comparison

**Size**: L
**Depends on**: F-X229, F-X230
**Test gate**: regression

Resolve [Issue382](https://github.com/tensorbee/rdocx/issues/382). Detect a
chart-data-only edit at both word and run granularity and record a revision.
A chart-data edit combined with adjacent text changes must also compare
successfully. After saving and reopening the redline, accept-all reproduces
the edited chart part, embedded workbook and text, while reject-all reproduces
the original. Run the exact supplied script, retain its unchanged-chart control
and independently inspect package relationships, chart caches and workbook
values. Preserve existing picture comparison, revision grouping, opaque XML
and atomic refusal guarantees. Qualify native and installed Python entrypoints.

### F-X246, Honor chart legend position and overlay during rendering

**Size**: L
**Depends on**: none
**Test gate**: differential

Resolve [Issue383](https://github.com/tensorbee/rdocx/issues/383) across Word
and PowerPoint chart rendering. Honor `c:legendPos` right, left, top, bottom
and top-right, defaulting to right when absent. When `c:overlay` is absent or
false, reserve space outside the plot so legend entries do not cover bars.
Qualify true overlay, absent legends and hidden-legend controls without losing
unmodelled chart XML or schema order. The exact supplied default, bottom and
left repros must produce distinct renders in both formats with no legend/plot
overlap. Compare independently measured plot and legend geometry and pinned
native Office renders in deterministic font mode. Attribute intentional hash
and raster deltas to this story. During design, explicitly decide the related
Python legend visibility, position and overlay request for both families and
record any residual before claiming full issue closure.

### F-X247, Preserve the common LaTeX inputs reported in Issue365

**Size**: L
**Depends on**: F-X234, F-X235
**Test gate**: differential

Complete the finite 73 input conversion matrix in
[Issue365's follow-up](https://github.com/tensorbee/rdocx/issues/365#issuecomment-6200740130).
Preserve its authenticated original script, all 73 distinct input rows and their
order. Cover the named Greek and mathematical symbols, relations, operators,
arrows, upright functions, operatorname/mathrm/text, binom, dfrac/tfrac and
spacing without losing atom/script ownership or meaningful text. Design any
forced fraction style, text whitespace or unsupported representation distinction
explicitly before implementation. This is a bounded extension, not unrestricted
TeX support, and does not reopen the completed S93 exact-formula contract.
The bounded conversion canonicalizes frac/dfrac/tfrac to stacked Bar fractions,
uses a parenthesized NoBar for binom, distinguishes upright functions from plain
math and normal text with existing properties, and preserves literal whitespace
and three distinct explicit space tokens. Forced TeX display/text style is not
preserved. Native font/atom corrections and fraction/short-display frames retain
their independently qualified geometry bounds.

Retain original output separately from a corrected observer whose only script
change makes the unconditional FAIL summary depend on actual losses. Require
zero unexpected diagnostics and independently inspected correct normalized
structure for all 73 inputs. Execute actual pinned Pandoc forward/reverse
qualification and native/render comparisons where new paint semantics require
it. Preserve existing bounds, schema order, opaque source, deterministic fonts,
historical oracle identities and applicable geometry/raster thresholds.
Qualify native and fresh installed Python save/reopen, real semantic mutation
failures and applicable publication, binding, WASM and hash riders. Issue365
remains open until this broader acceptance has evidence on main.


### F-X248, Validate identified paragraphs inside block content controls

**Size**: M
**Depends on**: F-X196, F-X211a, F-X222
**Test gate**: regression
**Spec reference**: `04-opc-and-packaging.md`, Checked Word operation source ownership, `10-bindings-spec.md`, Python Word document operations, and `12-testing-strategy.md`, Integrated Python compatibility qualification.

Resolve [Issue384](https://github.com/tensorbee/rdocx/issues/384). Valid paragraphs
inside block content controls retain `w14:paraId` and `w14:textId` without a
source/model validation-owner mismatch. Run the unchanged reporter reproduction
through `rdocx validate`, `Document.validate()` and `rdocx.validate_file`.
CLI succeeds with exit0 and Python raises no exception. Open, save and reopen
preserve both identifiers, namespace bindings and opaque control content.
Cover a Word TOC, nested controls and a valid unchanged ordinary paragraph.
Retain refusal of genuinely mismatched physical owners and malformed source.
Do not strip producer identifiers or bypass the owner check to accept a file.

### F-X249, Set typed content control values as Word does

**Size**: M
**Depends on**: F-X241
**Test gate**: differential
**Spec reference**: `04-opc-and-packaging.md`, Checked Word operation source ownership, `10-bindings-spec.md`, Python Word document operations, and `12-testing-strategy.md`, Binding tests.

Own the content-control-value group of [Issue385](https://github.com/tensorbee/rdocx/issues/385).
A successful fill removes the selected control's `w:showingPlcHdr`. Date fills
write the corresponding `w:fullDate` while respecting supported producer date
format metadata. Drop-down fills accept a declared value or display text, write
the declared display text and refuse an unknown item. Individual by-tag and
by-alias selectors raise `KeyError` when missing, with invalid values refused
before publication. The Python setters and `rdocx fill` agree after save/reopen.
Use the pinned reporter fixture and independent Word-produced typed controls.

This is new typed native behavior beyond F-X241's existing display-string
wrappers. Design exact date lexical/calendar admission, bound XML consistency,
ambiguous item handling and compatible missing-selector errors explicitly.
Preserve the distinct existing bulk bind contract, all-match selection, atomic
candidate publication, source ownership and unsupported-kind refusal unless
an explicit reviewed compatibility decision changes a named method. Do not
expand this repair into F-285 through F-289 control creation or full forms.

### F-X250, Complete everyday Word chart equation list and note APIs

**Size**: L
**Depends on**: F-X200, F-X202, F-X215, F-X247
**Test gate**: round-trip
**Spec reference**: `09-charts-spec.md`, The ChartML model and Python authoring and owned replacement, `08-rendering-spec.md`, Word OfficeMath layout and Authored Word page appearance and note references, and `10-bindings-spec.md`, Python Word formatting and checked list publication.

Own the Word chart read-back, display-equation, list-numbering and notes groups
of [Issue385](https://github.com/tensorbee/rdocx/issues/385). After save/reopen,
`Document.charts` lists document charts with their type, categories and owned
series names/values. Design ordering, supported chart families, source scope
and unknown imported-chart behavior against existing ChartML providers.
`Paragraph.add_equation(source, format=..., display=True)` produces
`m:oMathPara`, exposes the display flag on inspection and preserves the
compatible inline default and conversion diagnostics.

`add_numbered_list_item(..., restart=True)` starts a fresh count and following
items continue it. `Document.restart_numbering(paragraph, start=5)` assigns a
valid current paragraph to a new instance with the required start override.
`ListLevel(..., font="Arial")` writes the bullet-level font. Preserve numbering
identity, stable existing list behavior and current-document owner checks.
Footnote/endnote references carry the corresponding `FootnoteReference` or
`EndnoteReference` style. Public document removal by note id works after an
unrelated structural edit retires a held note handle, preserving other notes.
Reuse existing checked native removal rather than implementing a second path.

Run all four pinned reporter groups against fresh installed Python, inspect
expanded chart/math/numbering/note XML independently, and qualify affected
paint with existing deterministic/native controls. This does not reopen the
finite F-X247 conversion contract or complete F-283 navigation composition.

### F-X251, Refuse invalid Word values before publication

**Size**: M
**Depends on**: F-X201, F-X220, F-X238
**Test gate**: regression
**Spec reference**: `03-architecture.md`, Owned publication and causal paths, `10-bindings-spec.md`, Python Word document operations and Licensed embedded fonts in Python and CLI, and `12-testing-strategy.md`, Binding tests.

Own the five Word invalid-value cases and Word font CLI wording in
[Issue385](https://github.com/tensorbee/rdocx/issues/385). Saving a DOCX to a
`.pdf` path refuses before writing and names `to_pdf`. A duplicate tab stop at
the same physical position refuses without adding another stop. A page break
in a header refuses instead of storing content Word ignores. A malformed
language tag such as `not a tag!` refuses without mutation. An embedded font
face missing its `name` table refuses without creating a font record or part.
Use a licensed constructed-font control and preserve ordinary valid fonts.

`rdocx font` existing-output errors must not recommend unavailable `--force`.
Preserve input/output collision, no-overwrite and staged publication behavior.
Design the exact language/format/path admission and exception contracts,
including valid document variants and supported byte/stream routes, before
changing compatibility. Do not introduce a generic filename policy or change
unrelated setters. Run all five pinned tests and meaningful CLI refusal
controls with byte, output-absence and held-owner atomicity assertions.

### F-X252, Refuse newly invalid Word raw XML atomically

**Size**: M
**Depends on**: F-X211a
**Test gate**: regression
**Spec reference**: `04-opc-and-packaging.md`, Checked Word operation source ownership, `10-bindings-spec.md`, Python Word document operations, and `12-testing-strategy.md`, Integrated Python compatibility qualification.

Own the Word raw-XML group of [Issue385](https://github.com/tensorbee/rdocx/issues/385).
A checked paragraph `replace_xml` refuses a newly introduced unknown `w:`
child and a newly introduced foreign element not covered by applicable
`mc:Ignorable`. Refusal preserves document bytes, original physical owner,
held handles and unrelated package parts. Run the exact two pinned mutations
and valid edit controls, with independent schema/Word refusal authority.

Design a bounded admission rule for edited XML, not a whitelist of content the
renderer models. Preserve imported unmodelled XML verbatim, valid foreign
extensions, inherited namespace/compatibility scope and unchanged no-ops.
Retain schema child order, resource limits and existing checked-owner proofs.
No generic XML engine or second owner model is implied by this story.

### F-X253, Honor imported chart types and hidden master shapes

**Size**: M
**Depends on**: F-X209, F-X215
**Test gate**: differential
**Spec reference**: `06-presentationml-model.md`, The shape tree, `09-charts-spec.md`, The ChartML model and Python authoring and owned replacement, `08-rendering-spec.md`, The seam that makes this cheap, and `10-bindings-spec.md`, Live PowerPoint masters and layouts.

Own the PowerPoint chart-type and master-render groups of
[Issue385](https://github.com/tensorbee/rdocx/issues/385). Imported stacked
horizontal bars, stacked columns, marker-free lines and exploded pies report
the corresponding python-pptx chart type. Unknown types return `None` rather
than a falsely specific first enum for the plot family. Prove the four known
types independently, since the reporter test also allows `None` for them.
Preserve chart data, plot order and opaque XML through read/save/reopen.

A slide with `show_master_shapes=False` omits master-owned painted shapes from
PDF, PNG, `convert` and `render`, matching actual PowerPoint and LibreOffice.
Keep layout-owned shapes, slide-owned shapes, placeholders, inherited styling
and background behavior distinct. Qualify the pinned two-slide/master-logo
reproduction and true/absent flag controls with independent native exports and
negative controls that detect an erroneously retained logo. Existing pass
routing tests alone do not establish the requested master visibility contract.
Attribute intentional render deltas in a labelled behavior commit with an
exclusive deterministic baseline lease. Do not retune unrelated rendering.

### F-X254, Refuse invalid PowerPoint values XML and empty edits

**Size**: L
**Depends on**: F-X204, F-X206, F-X211b, F-X220
**Test gate**: regression
**Spec reference**: `06-presentationml-model.md`, Checked shape and relationship authoring, Validation and Checked XML owner replacement, `04-opc-and-packaging.md`, Checked PowerPoint XML transactions, and `10-bindings-spec.md`, Licensed embedded fonts in Python and CLI.

Own the PowerPoint invalid-value, raw-XML and `replace --map` groups plus both
PowerPoint font CLI points in [Issue385](https://github.com/tensorbee/rdocx/issues/385).
Saving a PPTX to `.pdf` refuses before writing. Slide dimensions outside1to56
inches refuse. Both `flip_h` and `flip_v` on table or chart graphic frames
refuse when PowerPoint cannot honor them. A table style must be built in or
actually present in the deck. Define exact valid boundaries and compatible
exception behavior without silently coercing values or discarding source.

Checked `element.replace_xml` refuses newly introduced unknown or misplaced
`p:` and `a:` children, including the pinned shape, geometry, text-frame and
slide owner cases. `validate()` flags those actual schema violations in
imported inputs. Refused edits preserve bytes, held physical owners and
relationships. Preserve opaque imported content and valid Ignorable extensions,
namespace scope, child order and the existing source-owned transaction model.

A replacement-map pair without `expect` that matches nothing refuses as the
single `-p` route does, without publishing output. Retain explicit `expect=0`
and valid multi-pair semantics. `rpptx font remove` with a missing name exits
nonzero without publishing a pretend removal, and existing-output errors do
not recommend unavailable `--force`. Preserve staged no-overwrite behavior.
Run the exact pinned parameterized tests, both frame kinds and flip axes,
valid schema and native controls, and separate CLI failure/atomicity controls.
Design the bounded admission contract and split this story if actual work
exceeds its estimate, without dropping any of these acceptance criteria.

### F-X255, Prepare Word 0.16.2 and PowerPoint 0.14.2 patch releases

**Size**: L
**Depends on**: F-X221, F-X248, F-X249, F-X251, F-X252, F-X253, F-X256, F-X257, F-X258
**Test gate**: release regression
**Spec reference**: `10-bindings-spec.md`, Packaging, and `15-build-and-toolchain.md`, Packaging, Publishing and Release process.

At the user's end-S95 release request, prepare the exact seven-package Word
Rust/CLI family and Python distribution at0.16.2 and the exact fifteen-package
shared/PowerPoint Rust/CLI family and Python distribution at0.14.2. Preserve
the existing version lines, unified allowlists and release workflow. Align
binding manifests, internal pins, lockfile, current version assertions and
metadata. Keep the unpublished PowerPoint WASM carrier at0.12.1 and preserve
historical release notes, registry records and performance observations.

Authenticate the contribution inventory since the actual published0.16.1 and
0.14.1 tags. Write family-specific notes with included issue/PR links, actual
contributor credit, direct or hardened-equivalent provenance and bounded
acceptance claims. Disclose the approved Rust rendering struct source changes,
ZIP9 public error type boundary and newly refused authored inputs. Patch
numbering does not imply full source compatibility. Do not claim whole
Issue385 or Issue386 closure, future form authoring, or deferred native interoperability.

Qualify all22 genuine locally patched publication dry-runs, exact archive
inventories below10MiB and newly measured current README rows. Inspect fresh
installed artifacts, metadata and priority runtime under clean Python3.9 and
3.12, with strict typing and stub checks under3.12. Retain both WASM graphs,
deterministic hashes and pixels. Run the actual both-family hosted build-only
rehearsal at the reviewed source SHA and authenticate its downloaded six wheels
and source distribution per family. Preserve separate actual observer outcomes
and immutable historical evidence. Preparation does not publish. Final full
verification, independent sprint review and close precede `/release` from the
exact reviewed main merge SHA, shared/PowerPoint first, with separate final
approval per family before tags or registry publication.

### F-X256, Refuse ambiguous Word numeric units and preserve line spacing

**Size**: M
**Depends on**: F-X239
**Test gate**: regression
**Spec reference**: `10-bindings-spec.md`, Python API shape and the relevant Word or PowerPoint checked operations, and `12-testing-strategy.md`, Binding tests and Integrated Python compatibility qualification.

Own Issue386's Word space_after=6, font.character_spacing=2,
update_section(margin_top=1440) and line_spacing=2 cases. Design the finite
bare-number and typed Length contract before changing semantics. Match the
pinned python-docx behavior or refuse before mutation with the supported
Pt, Twips or multiple-spacing route named explicitly. Section geometry is a
unit-interpretation issue even when a tiny EMU value remains nonzero. Preserve
intentional zero, None, supported signed character spacing, truncation,
absolute typed spacing and valid section dimensions. Cover finite/nonfinite,
bool/type, save/reopen, held-owner and before/after package controls. Do not
expand this into a generic unit engine or silently alter all integer setters.

The acceptance source is [Issue386](https://github.com/tensorbee/rdocx/issues/386), reported against main d44a69af. Pin its original body and script separately from the existing Issue385 twelve-case union. Its self-catching script exit status is not acceptance. Report actual row outcomes and independent saved-package observations. A reported Python3.14 environment is not a new runtime qualification claim. This story is included in active S95 at the user's explicit request and gates F-X255 final release preparation. Completion alone does not authorize issue closure.

### F-X257, Complete remaining Word names and legacy dropdown diagnostics

**Size**: L
**Depends on**: F-X238, F-X241, F-X252
**Test gate**: regression
**Spec reference**: `10-bindings-spec.md`, Python API shape and the relevant Word or PowerPoint checked operations, and `12-testing-strategy.md`, Binding tests and Integrated Python compatibility qualification.

Own Issue386's newly named Word compatibility surfaces: frozen section
left_margin guidance, enum.dml.MSO_COLOR_TYPE and color.type comparison,
TabStop.alignment assignment, custom_properties set/delete/membership, and
paragraph._p plus run._r and run._element diagnostics. Match the pinned
python-docx behavior or refuse before mutation naming the actual supported
route. Keep frozen snapshots distinct from live document.section handles.
Design existing string-return compatibility before selecting enum returns.
Private XML names must guide callers to existing xml/checked replacement
providers, without an lxml graph or a second owner model.

Repair the legacy FORMDROPDOWN string diagnostic so it names the actual
received type and supported nonnegative index/entry route. This is distinct
from F-X249's typed SDT value/display behavior and must retain atomic refusal.
Default List Bullet/List Number and one-dimension picture refusal already have
qualified actionable alternatives under F-X238. Do not duplicate that work or
claim new default-template numbering or native aspect-ratio semantics.
Retain the exact reproduction, independently observed returns and saved XML,
existing consumers/stubs, source/handle atomicity and positive provider controls.

The acceptance source is [Issue386](https://github.com/tensorbee/rdocx/issues/386), reported against main d44a69af. Pin its original body and script separately from the existing Issue385 twelve-case union. Its self-catching script exit status is not acceptance. Report actual row outcomes and independent saved-package observations. A reported Python3.14 environment is not a new runtime qualification claim. This story is included in active S95 at the user's explicit request and gates F-X255 final release preparation. Completion alone does not authorize issue closure.

### F-X258, Complete remaining PowerPoint names color and language contracts

**Size**: M
**Depends on**: F-X239, F-X211b
**Test gate**: regression
**Spec reference**: `10-bindings-spec.md`, Python API shape and the relevant Word or PowerPoint checked operations, and `12-testing-strategy.md`, Binding tests and Integrated Python compatibility qualification.

Own Issue386's slide.slide_id, color.type and theme_color enum comparisons,
enum.lang.MSO_LANGUAGE_ID and font.language_id, shape._element and
text_frame._txBody requests. Match the pinned python-pptx behavior or refuse
before mutation with the existing native route named. F-X239's import-only
color enum acceptance did not promise enum-valued returns. Design concrete
return compatibility and finite language/identifier mappings before changing
existing string consumers. Do not imply a full LCID/locale engine or introduce
a second XML owner or lxml object graph. Preserve imported identities, chart
and layout/master owners, source XML, saved/reopened values and current stubs.
Qualify every named row individually, with before/after bytes and held-owner
checks for assignments and explicit supported controls.

The acceptance source is [Issue386](https://github.com/tensorbee/rdocx/issues/386), reported against main d44a69af. Pin its original body and script separately from the existing Issue385 twelve-case union. Its self-catching script exit status is not acceptance. Report actual row outcomes and independent saved-package observations. A reported Python3.14 environment is not a new runtime qualification claim. This story is included in active S95 at the user's explicit request and gates F-X255 final release preparation. Completion alone does not authorize issue closure.


### F-X259, Repair reviewed consistency defects and strengthen acceptance gates

**Size**: M
**Depends on**: F-283, F-284, F-X254
**Test gate**: regression
**Spec reference**: `08-rendering-spec.md`, Numbering-aware heading placement, `03-architecture.md`, structured template evaluation, `02-scope-and-non-goals.md`, Modern DOCX capability matrix, and `12-testing-strategy.md`, Numbering-aware navigation regression and template controls.

Own B1, S1, S2 and N1 from `.claude/reviews/S95.11-S95.2-code-quality-evaluation.md`. Share unnumbered STYLEREF caller semantics in the existing numbering formatter, retaining REF full-context behavior. Compare multilevel n/r/w and t values across evaluation, actual positioned rendering, update and save/reopen. Preserve implicit and explicit template lexical scopes for empty, single and multiple records in both grammars, while still rejecting malformed syntax, wrong intermediate kinds and known missing root properties. Keep late-error rollback and opaque XML ownership intact. Simplify the reviewed XML traversal predicate without changing its acceptance grammar.

Reconcile completed capability rows and enforce their live-owner invariant during metadata adoption. Strengthen the canonical design, implementation, review, verification, integration and completion commands and their existing reference skills with consumer maps, measurable acceptance, discriminating cases and final-state checks. Regenerate adapters. Process changes remain separate from behavioral commits. No new public API, crate, module or dependency is required. Final sprint full/hash/pixel/rider acceptance and independent review remain due, without rewriting historical acceptance records.

The 2026-10-22 scope includes [Issue400](https://github.com/tensorbee/rdocx/issues/400)
and candidate [PR401](https://github.com/tensorbee/rdocx/pull/401) at
62124737c428a77e0c4fec52b56665c67f221e7c. TOC outline-derived entries must
respect an explicit heading range while outline-only, body-text suppression and
custom-style selectors keep their own semantics. Qualify native, Python and CLI
rebuild with inherited/direct outline sources, lower and upper range bounds,
and saved/reopened entries. Contributor-reported Word observations are not
workspace-native acceptance evidence.

### F-X260, Restore live handles and bound structural edit cost

**Size**: L
**Depends on**: F-X211c, F-X237
**Test gate**: regression
**Spec reference**: `10-bindings-spec.md`, Python handle ownership and checked XML mutation, `03-architecture.md`, owned publication, and `12-testing-strategy.md`, Binding tests and Integrated Python compatibility qualification.

Resolve [Issue388](https://github.com/tensorbee/rdocx/issues/388) and [Issue389](https://github.com/tensorbee/rdocx/issues/389). [PR393](https://github.com/tensorbee/rdocx/pull/393) at beb9c448d0d99636a799d95f718acccb9ea55646 stays a candidate and is not merged.

Word cell, row and table property setters keep held and fresh paragraph and run handles when every current owner relocates to one candidate address. A real content replacement still retires the removed owner. PowerPoint `add_run`, `add_field` and `add_paragraph` keep earlier paragraph and run handles. An already materialised paragraph collection is not refreshed.

The seven Issue389 operations edit one owner. They are PowerPoint `add_textbox`, alt text, `left`, `fill.solid` and `replace_xml`, plus Word `replace_xml` and `remove_content`. A visit counter fails when the edit reads an unrelated slide or body block. The release-build large-to-small ratio below 3 is recorded with the final sprint. Debug timings do not pass. `Document.remove_content_range(start, end)` removes a half-open direct body range in one transaction, returns the removed count, and refuses a reversed or out-of-bounds range without publishing. It does not recurse into tables. Shared media and a refused XML edit stay on the checked package transaction.

The local tests are the Issue388 handle tests and `issue389_local_edits_do_not_scale_with_unrelated_package`. Installed product suites, the unchanged hash harness and the release ratio remain final-sprint evidence. Neither issue closes from this story.

The 2026-10-22 scope also includes read-only handle creation from
[Issue398](https://github.com/tensorbee/rdocx/issues/398) and candidate
[PR399](https://github.com/tensorbee/rdocx/pull/399) at
34dfd42782de08bc331a5f6c819774720bb60067. Preserve all three reporter
large/small ratios below3, including cold calls, whole body/cell walks,
first/last table position and nested/related owner correctness after edits and
reopen. Per-state warm-up is not acceptance for a failing first-call script.
Derived current-state indexes must not become a second ownership authority or
survive a mutation with stale routes. Candidate
[PR397](https://github.com/tensorbee/rdocx/pull/397) at
d9721353314ba969c05bd9f886bdd24d15d51a8d contributes another Issue389
approach but leaves Word edit costs unresolved. Its range signature/error and
new public comparison APIs do not replace the approved contract. All candidates
remain unmerged and all new acceptance remains pending.

### F-X261, Resolve Word package preservation and inspection contributions

**Size**: L
**Depends on**: F-X238, F-X220, F-X241
**Test gate**: regression
**Spec reference**: `04-opc-and-packaging.md`, checked Word source ownership and embedded fonts, `10-bindings-spec.md`, Word properties and checked XML owners, and `12-testing-strategy.md`, Binding tests and Word checked XML qualification.

Python custom properties iterate, measure, pair and look up names on the existing class, in native part order. An absent part has length 0. Style edits keep unmodelled root children, including `w:latentStyles`, in schema order. Picture removal drops a media part only when the candidate package proves it unreachable. Shared targets, pop then reinsert, and caller-embedded unused media stay. A plain sfnt font part is copied as stored. Other accepted faces are deobfuscated. An unsupported content type names the part. `validate` names a header or footer relationship whose target is not that story part. `CommentRef::resolved` is `Option<bool>`. Python is `bool` or `None`. A missing `commentsExtended` entry is unknown. A library-written comment that still has an extension is unresolved. The CLI lists only an explicit true as resolved.

Checked `replace_xml` binds a root attribute whose prefix is declared on the same root, in either order. An unbound prefix refuses without publishing. `StoryItem.xml` carries the namespace declarations a paragraph snapshot already writes. `part_names` publishes the save-equivalent entry names in lexicographic order, each with a leading slash. That public order is distinct from `zip_entries` writer order. `part_xml` reads the same entries, including content types and relationship parts. Ordinary part bytes are borrowed. Missing, binary, and non-UTF-8 parts, including UTF-16, still refuse. Default paragraph format accepts `Length` for `space_before` and `space_after`. `line_spacing` on the default, paragraph, and style surfaces uses the composed Q10 rule. `Length` is exact. A non-bool int or float is a finite line multiple. `None` clears the line and the rule. An omitted value preserves both. Bool is `TypeError`. Non-finite input and a raw product outside the closed signed 32-bit range are `ValueError`. An exact stored-grid multiple normalizes back to its signed numerator. Other finite values truncate toward zero only inside that range. A same represented value preserves an absent line rule. `exact` and `atLeast` read as a length. `auto` and a missing rule read as the stored value divided by 240. Native `auto_line_spacing` is infallible exact-grid normalization and stays separate from the Python refusal. Off-grid values keep truncation, saturation, and NaN becoming 0. A story-item paragraph edit updates a qualified text box and its admitted alternate together, or changes neither, and then the handle is stale.

The constructed remove, reinsert and `set_header_image` sequence keeps a reachable image. The private unreduced control-owner document stays unqualified. Six reduced rows do not close Issue 390. PR395 and PR396 stay unmerged. Installed product suites, deterministic font render, both WASM graphs and the unchanged hash harness remain final-sprint evidence.

### F-X262, Resolve PowerPoint authoring and table-render contributions

**Size**: L
**Depends on**: F-X205, F-X206, F-X258
**Test gate**: regression
**Spec reference**: `06-presentationml-model.md`, shape and text models, `08-rendering-spec.md`, preset geometry and Tables, `10-bindings-spec.md`, Python PowerPoint surfaces, and `12-testing-strategy.md`, Binding tests and render fidelity controls.

Slide placeholders iterate by ascending idx. Layout and master placeholders iterate in document order. Idx lookup stays on `placeholders[idx]`. Percentage transparency, gradient position, bullet percent, and baseline use ties-to-even rounding. EMU, twips, time, and adjustments still truncate. `MSO_SHAPE.UP_ARROW` is 35. The generator adds the published `upArrow` geometry because the ECMA source duplicates `upDownArrow` and omits `upArrow`. Painted table rows grow for wrapped text, spans, margins, and unwrapped vertical text. Stored `a:tr/@h` stays. `TextFrame.clear` leaves one paragraph, keeps its properties, and drops runs. Empty text leaves no runs. An empty notes line keeps the first regular run. A cell-run address uses the slide hyperlink relationship. `target_slide` on a cell stays refused. Bullet size accepts a percentage float or a `Length`. `remove_style` removes `p:style` from a shape or connector. An unsupported kind raises and does not publish.

[Issue392](https://github.com/tensorbee/rdocx/issues/392) stays open until the final sprint evidence exists. Candidate [PR394](https://github.com/tensorbee/rdocx/pull/394) at e9f9fbe7b86388b8702af5757bdfa7e4e4fc6596 stays unmerged. Its functional parent f9d165e77392b57a58223046d8cd551220c61a3a could not be re-read from this repository. Installed suites, the pinned viewer, the PowerPoint pixel baseline, both WASM graphs, and the hash harness remain final-sprint evidence. This story owns any PowerPoint paint baseline. The Word 49 hash and seven-pixel baseline stay unchanged.


### F-X263, Prepare Word 0.16.3 and PowerPoint 0.14.3 patch releases

**Size**: L
**Depends on**: F-X259, F-X260, F-X261, F-X262, F-285, F-286, F-287
**Test gate**: release regression
**Spec reference**: `10-bindings-spec.md`, Packaging and CI, `15-build-and-toolchain.md`, Packaging, Publishing, Release process and CI job matrix.

The user requests both Rust and PyPI releases after S95.3 completion and all
verification, explicitly retaining Word0.16.x and PowerPoint0.14.x. Fresh
registry inventories select absent0.16.3 and0.14.3 across the exact seven and
fifteen published Rust packages and matching Python projects. Recheck absence
before publication. Align current manifests, workspace pins, lock records,
Python projects, examples, current assertions and family contribution notes.
Preserve immutable historical evidence, external dependency versions and the
separate nonpublished WASM boundary. Preparation adds no product behavior.

Require genuine verified22-package publication dryrun, ordinary source-bound
wheels and CLIs, clean Python3.9/3.12 priority runs, strict3.12 typing/stub
checks, both WASM graphs and unchanged output baselines. Actual build-only
wheels.yml execution must bind reviewed source, all deciding jobs and exact
unique artifacts. Inspect and test downloaded host wheels as actual producers.
Keep unresolved native, fidelity and private-input qualifications explicit.
The source-availability checkpoint may push only the reviewed clean sprint
ref after all named local checks and independent microscope pass. It does
not permit a merge, tag, upload or feature completion before hosted acceptance.

All seven prerequisites must reach their applicable actual completion or
approved genuine local prefix checkpoint before implementation. Drafting and
registry/carrier research do not satisfy that boundary. This release-preparation
story is the eighth S95.3 story under the user's added release request, an
explicit scope expansion beyond the normal seven-story planning cadence.
Only close-sprint closes the sprint. Subsequent release commands require the
separate exact-main-SHA final approval, shared/PowerPoint family first.


### F-X264, Repair Word defaults package inspection and comment projection

**Size**: L
**Depends on**: F-X260, F-X261
**Test gate**: regression
**Spec reference**: `10-bindings-spec.md`, Python Word formatting and checked list publication, and Word checked XML owner authority. `04-opc-and-packaging.md`, The package, and Part naming. `03-architecture.md`, Owned publication and causal paths. `12-testing-strategy.md`, Checked Word comment anchor projections, and Word checked XML qualification.

In progress. Not delivered. The current mechanism is the approved spacing, comment-snapshot, and package-view contract. Final Word evidence and the full acceptance gate remain pending. Donor tests, contributor CI and benchmarks are not local proof.

Default, paragraph, and style line spacing share the Q10 rule. `Length` writes exact spacing. A non-bool int or float is a finite line multiple. `None` clears the line and the rule. An omitted value preserves both. Bool and other non-numeric types are `TypeError`. Non-finite input, a raw scaled product outside the closed signed 32-bit range, and a huge int whose conversion overflows `f64` are `ValueError`. An exact stored-grid multiple normalizes back to its signed numerator, including when the raw product is one ulp away. Other finite values truncate toward zero only after that bound, so `1.0021` becomes 240. A same represented value preserves an absent line rule. A new numeric value writes `auto`. Native `auto_line_spacing` is infallible exact-grid normalization. An exact stored-grid multiple becomes its signed numerator. Truncation, saturation, and NaN becoming 0 stay on every other value. Python refusals stay off that native setter.

Accepted comment text is one enclosing non-cell physical flow. Table cells in that flow are joined by newlines. An independent nested text box is excluded. `comment_anchor_snapshot_results` lists one result per comment. `comment_anchor_snapshots` is the strict wrapper over that body. Read-only `anchor_issue` stays outside seven-field metadata equality. Creation and movement require one destination owner. Validation walks every admitted marker in physical source order first. Only then is a valid unique same-part cross-owner bookmark, comment, or permission pair omitted from story ranges, and its name or id stays occupied. A proofing pair that crosses owners is refused. Returned ranges keep the legacy order, and owner-local ordinals stay. The name uniqueness filter still applies when a checked pair fails and paragraph projection succeeded.

`part_names` and `part_xml` read `zip_entries`. `zip_entries` is the order `write_to` serializes. Public `part_names` sorts those names lexicographically and adds a leading slash. That public order is distinct from the writer order. Metadata bytes are owned. Ordinary part bytes are borrowed. An invalid unrelated part fails the inspection with the same save error.

A neighboring self-closing paragraph in a header, footer, footnote, or endnote is part of field inventory. Endnote `PAGE` output remains a separate unmeasured output commit. A body range across a table includes the cell paragraphs. A `PAGEREF` whose bookmark is in another owner, and a generated table page range across cells, stay a named limitation outside the gate.

[Issue402](https://github.com/tensorbee/rdocx/issues/402) and candidate [PR414](https://github.com/tensorbee/rdocx/pull/414) at 3d3d42db0f9c66f26efb4ab32f37864d8bfb131e stay unmerged. [Issue405](https://github.com/tensorbee/rdocx/issues/405) and candidate [PR412](https://github.com/tensorbee/rdocx/pull/412) at 38fefb1730b474cca5e34f2b7996fc448ac38993 stay unmerged. [Issue406](https://github.com/tensorbee/rdocx/issues/406) and candidate [PR409](https://github.com/tensorbee/rdocx/pull/409) at 7df1c7e0106ee04c91171e4be41771d8504993a1 stay unmerged.

### F-X265, Preserve fragment relationship targets and duplicate styles

**Size**: M
**Depends on**: F-X261
**Test gate**: regression
**Spec reference**: `04-opc-and-packaging.md`, Relationship types, and Picture extraction and one-shot publication. `03-architecture.md`, Shared Word document operations. `10-bindings-spec.md`, Word tables, physical pictures and internal links. `12-testing-strategy.md`, Word document-operation parity controls, and Word table, picture and paired-owner controls.

Local implementation is in the claimed worker. Final sprint verification, hash, installed typing, WASM and native Word evidence remain pending. Donor tests, contributor CI and benchmarks are not local proof.

[Issue404](https://github.com/tensorbee/rdocx/issues/404) and candidate [PR411](https://github.com/tensorbee/rdocx/pull/411) at 3c9c296c276f69d2b6cc8a1eab5674627709887f stay unmerged. Picture byte identity holds for both insertion orders, the default path and reuse turned off. Q17, answered 2026-10-23, qualifies A2 on the actual available unused-relationship reproducer. Exact inserted picture bytes hold through policies, save and reopen, including the best available copied-target and body-replaced scenario. Local RED then GREEN on those available cases is mandatory. The original unreduced input is unavailable and stays unverified. It is a reporter follow-up after a concrete tested fix, and it is not a final acceptance blocker. Donor image 9 and image 10 remain a reconstructed additional case and are not claimed equivalent. Returned image and hyperlink relationship IDs retain the intended targets through intervening staged edits. Save and reopen retain the referenced target bytes. Chart and template publishers are in scope for the same relationship rule. After an actual tested fix is available on a reviewed sprint ref, or in the proper close phase, the user authorizes a reporter comment that invites a test of the original image and a reopen if it still fails. This record does not send that comment.

[Issue408](https://github.com/tensorbee/rdocx/issues/408) and candidate [PR410](https://github.com/tensorbee/rdocx/pull/410) at 4070a7886d10bced0e6da60d28e351fbc9b8a831 stay unmerged. Equal style definitions keep the first definition and add no duplicate across repeated imports. When the source first definition differs from the target first definition, import exactly one renamed copy of the source first definition. A shadowed later definition never forces a copy. Shadowed dependencies are not imported. Default-flag validation applies. The target keeps duplicate style XML verbatim. Template, building-block and rich-merge consumers follow the same rule.

### F-X266, Bound Word body reads and structural edit cost

**Size**: L
**Depends on**: F-X260
**Test gate**: regression
**Spec reference**: `10-bindings-spec.md`, Python Word document operations. `03-architecture.md`, Owned publication and causal paths. `04-opc-and-packaging.md`, Checked Word operation source ownership. `12-testing-strategy.md`, Binding tests, and Word document-operation parity controls.

Pending future intent only. Donor tests, contributor CI and benchmarks are not local proof.

[Issue407](https://github.com/tensorbee/rdocx/issues/407) and candidate [PR415](https://github.com/tensorbee/rdocx/pull/415) at 0fbf3e96709198dbd01b9e810181109d106d9f68 stay unmerged. The original comparison is 100 paragraphs against 1000 paragraphs, each with six verbose formatted runs, on three original calls. On the actual same release host the ratio is at most 3 times max(small, 1 ms), with an operation-count proof. No concurrent compilation is part of the measurement. Assess every additional donor route: run, table and cell XML, body paragraph and table adds, inserts and remove-range paths, plus fallbacks. Preserve held handles, refusal, namespace, unknown bytes and the debug full-path comparison.

### F-X267, Bound PowerPoint mutation cost across public publishers

The bounded native remediation covers visibility ownership, native numeric aliases, all four wipe directions, a shared raster/SVG linear alpha mask with explicit unsupported PDF effects, and six native SmartArt text profiles. Canonical animation fixtures isolate plain paint and preserve all nine clocks and thresholds. Historical shadow falloff and expanded paint-domain failures remain the explicit F-X269 follow-up. Native capture, trusted pin adoption and final gates remain required.

**Size**: L
**Depends on**: F-X260, F-X262
**Test gate**: regression
**Spec reference**: `10-bindings-spec.md`, Packaging, Explicit PowerPoint text fitting, and PowerPoint footer, field, theme and transition authoring. `04-opc-and-packaging.md`, Checked PowerPoint XML transactions. `03-architecture.md`, PowerPoint checked XML ownership. `12-testing-strategy.md`, PowerPoint checked XML qualification, and PowerPoint footer and transition acceptance.

Local implementation stores part bytes in `Arc<Vec<u8>>` and reuses a trusted read baseline. Timing acceptance, the measured M21 digest and all 248 calls require actual selected-artifact evidence and current source applicability. Donor timings are not evidence.

[Issue403](https://github.com/tensorbee/rdocx/issues/403), candidate [PR413](https://github.com/tensorbee/rdocx/pull/413) at bdf22890de1762d025b89b83b549c56941ef7199 and stacked candidate [PR416](https://github.com/tensorbee/rdocx/pull/416) at 768f8c109bd43fb9c1f6ecdfe2d913382bcc0368 stay unmerged. The inventory is all 248 public mutating calls from the external pin 3374348a48164f198ef077af46df485d0a1c469d. 159 of those calls grow with the deck, not only the five cases already recorded. Record 5 and 20 slide timings and 10, 40 and 80 media-rich timings, plus counters. Whole-deck operations and fallbacks that are by design are documented as such. PR413 alone leaves 107 package-bound calls. PR416 is incremental only once, on top of PR413 head bdf22890de1762d025b89b83b549c56941ef7199. Q9 on 2026-10-23 allows a bounded Rust change from owned `Vec<u8>` part storage to `Arc<Vec<u8>>`. Python stays unchanged. Prepared releases retain Word 0.16.4 and shared/PowerPoint 0.14.4, with the Rust shared-buffer migration stated prominently for both families. Q13 adopts the three PR416 behavior changes only as separate declared reviewed behavior commits: untouched slide bytes and digest, `fit_text` local scope, and transition and footer owner scope. The contract is approved. The local implementation is reviewed. Digest and timing acceptance bind the selected artifact, all 248 calls, original workloads and disclosed safety fallbacks through exact current source applicability. The pins, the Q13 behavior labels, and the expected deltas stay. Preserve atomicity, errors, bytes and handle validity across new, reopened, in-memory, signed and embedded paths.

### F-X268, Bound Word owner inventory and unchanged package staging

**Size**: L
**Depends on**: F-X266, F-X267
**Test gate**: regression
**Spec reference**: `03-architecture.md`, Owned publication and causal paths. `04-opc-and-packaging.md`, The package, and Checked Word operation source ownership. `10-bindings-spec.md`, Python Word document operations. `12-testing-strategy.md`, Binding tests, and Word document-operation parity controls.

In progress. The intended scope remains all eight mechanisms. Atomic refusal is implemented for the four checked Rust insertion methods and the seven existing Python paths. Qualified body splices and the owner-piece prefix are implemented. Prepared publication installs the prepared owner indexes and piece cache. Returned paragraph and table owners use that inventory with the existing native fallback. Opened-package staging is implemented for the current opening only. A checked byte reopen skips ZIP staging only for literal `PackageReadLimits::UNBOUNDED` and a trusted byte-opened baseline. New, in-memory, Flat OPC, limited and hook paths keep the checked ZIP fallback until a later legitimate byte open. Current proofs cover that opening, the main frame, relationships and identifier categories. There is no historical opening chain. Debug counters record namespace and reopen input bytes, including nonzero changed-header identifier work. Direct body addressing is implemented in source. The shared span writer matches existing document bytes, including conditional `w14`. The address cache stores XML-only facts for the same head and tail and exact aligned child bytes. One covering body frame is eligible. A raw span that crosses a body child boundary uses the checked full reader. A split raw paragraph that stays inside one body frame still uses that fallback. Prefix and suffix reuse keeps occurrence and order. `MainBodyScans` is one retained address scan record. It is independent of the parsed opening record and exists for a new document that has no opening record. Both reopen routes carry that scan record only for an exact main-part frame and exact child bytes. There is no history chain. `direct_body_item_location` stays hidden. Python `body_locations` serves pop, insert, clone, move and insert_document, and the body arm of `TableLocation::native` is the other consumer. Debug `_main_body_block_scans` is cumulative, does not reset on read, and counts actual address-scan attempts and whole-fallback children, including failed attempts. Frame scans, whole serialization, hashes, copies and other validation stay separate costs. There is no constant-time total and no stable Python API. Piece guards for a field, a tab stop or a bookmark remain model-based. Addressing reads fresh serialization and does not copy those typed facts. Main-part child staging is implemented in source with separate current serialization and retained-source read records. `holds_field` excludes value-only reuse. Parsed normalizing source does not grant writer reuse. Exact part identity and normalized parsed output qualify retained read facts across reopen. A narrow parsed-frame proof preserves producer body-leading whitespace, while alternate roots keep the whole parser. Drawing-ID edits use the same current-part reconstruction and keep the checked whole parse when unavailable. Scoped replacement proof and child canonicalization are implemented in source. Physical selection, context-bound decoder facts, checked disjoint child edits and whole-path refusal controls preserve the original fallback. Whole mechanism qualification remains in progress. Not delivered. The design is approved on 2026-10-24. Codex root approved the refresh2 extension the same day. Codex root approved the refresh3 extension on 2026-10-24 after reading the full corrected contract and the four-file delta. The canonical HEAD is `d6cefc239ab7de0d4dae63e13d730da558d3a3a5`, plus the working draft. The extension is the same story and its seventh mechanism. It adds A10 and C7. The new helpers stay the captured signatures. The staging counter stays six units. The 73 flat calls, the 5 linear calls, and the 252-call catalogue stay the same. Q22 covers the added cache layers. No new question is opened and no timing promise is added. The prior approved scope stays approved. PR421 stays an unmerged candidate and is not accepted code. This record is that Root review. It is not a self-review. Remaining performance work is still planned. No final gate pass is claimed. F-X266 and F-X267 satisfy the approved local provider prefix. F-X268 follows the integrated F-289 and F-290 source with shared leases released. Final provider and sprint acceptance remain pending. The test gate stays regression. The 10 to 17 developer-day figure stays historical for the scope before PR422. The approved refresh4 extension records a provisional 12 to 21 developer-days. Reassess it after decomposition. It is a planning judgment, not a measurement, not a capacity promise, and not actual work. The 7 to 12 figure recorded at the first approval stays historical. None of these figures is added to the seven-story 27 to 41 figure.

Codex root approved the refresh4 extension on 2026-10-25. The baseline is `d1f42516eb3747442fe4304a6331eab946dc9a0e`. Fact cutoff is 2026-10-24T23:05:39Z. It is the same story and its eighth mechanism. It adds A11 and C8 and extends A10 counted work from 9 calls to 14. A10 stays independent of the timing gate. The new private helpers stay the captured signatures. The staging counter stays six units. The current flat set is 79. The historical Q23 set of 73 stays historical. The 5 linear calls, the 252-call catalogue, the original 407 gate, and the PowerPoint 248-call run stay. Q22 covers the added `decodes` fact. Q24 is answered. The prior approved scope stays approved. PR422 stays an unmerged candidate and is not accepted code. F-X268 is in progress, owner codex. F-290 is unaffected. No final gate pass is claimed.

The full picture inventory reuses existing actual source reads for ordinary picture-free direct main-body paragraphs and completely plain table blocks under exact current source, frame and namespace proofs. Direct paragraph spans match exactly. A table certificate covers only a complete TableCell owner and its paragraph strictly inside that same table. Raw/control/revision/grid/property sidecars, nested tables and nonplain paragraphs decline. All story and owner traversal, scope closure, picture validation and error ordering remain authoritative. Opaque, private, drawing-bearing, related and unproved cases keep the original parser. Actual warm-hit and real force-off controls accompany the unchanged final timing rider. No new retained cache or public API is introduced. Qualification remains in progress.

Canonical relationship and retained-source readback reconcile exact validated values into the current owned model instead of copying every equal private-free child. Mandatory source reads, complete frame replacement, resource validation and full rollback remain. Drawing no-op publication still requires exact source bytes and complete actual model equality. Original private and whole fallbacks, retained slot rejection, record publication and signature authority remain. These changes introduce no retained cache or public interface. Their actual mechanism evidence does not complete the timing or memory rider.

Field-free picture insertion can share an exact immutable story projection across direct-item selection and body boundary discovery, and share its reopened projection for the final returned location. Field-bearing sources keep their original scan schedule. Namespace vectors are shared only within a scanner, with ordered copy-on-write declaration updates and all original attribute checks. No persistent cache or public API is added.

The one regression gate covers native and Python atomic namespace guards, owner-inventory reuse, unchanged package staging, eligible in-memory reopen, direct-body addressing, main-part body-child staging, scoped replacement proof, and deterministic work controls. The same gate carries a final release rider for the pinned 252-call catalogue, the current 79 flat calls, the five linear calls, the original 407 gate, the F-X267 248-call run, and a memory measurement. The body-child calls are counted-work obligations inside that regression gate. The approved counted-work set is 14. The current flat set is 79. The historical Q23 flat set of 73 stays historical. The five linear calls stay. That rider is not a second test gate. Q22 measures each added cache layer, the `decodes` fact, and the combined footprint. No question is pending. F-289 and F-290 publication and related-owner proofs stay in force.

Q18, answered by the user on 2026-10-24, is "Allow caching with measured memory use (Recommended)". A retained parse and package cache needs actual memory measurements, documented fallback cost, and unchanged correctness. The donor claim of 68 MiB extra at 6 MiB main XML is unverified.

Q19, answered by the user on 2026-10-24, is "Refuse atomically in Rust and Python (Recommended)". Affected body insertions refuse before mutation when a retained namespace owner would make saving fail. Valid documents keep working. The behavior change is a separate labelled commit.

Q21, answered by the user on 2026-10-24, refines Q19. It is "Add checked Rust methods (Recommended)". The four existing infallible Rust methods keep their legacy behavior. The new methods are `try_add_paragraph(&mut self, text: &str) -> Result<Paragraph<'_>>`, `try_insert_paragraph(&mut self, index: usize, text: &str) -> Result<Paragraph<'_>>`, `try_add_table(&mut self, rows: usize, cols: usize) -> Result<Table<'_>>`, and `try_insert_table(&mut self, index: usize, rows: usize, cols: usize) -> Result<Table<'_>>`. Python uses a checked path for every affected alias. Old Rust signatures do not change to `Result`. The later design names existing index and error behavior. There is no general XML framework.

Q20, answered by the user on 2026-10-24, is "Use these bounds and report residuals (Recommended)". Every targeted call at 100 paragraphs is at most 1.5 times the 25-paragraph time plus 5 ms. The pinned 252-call catalogue is measured and each residual stays individual. The original Issue 407 gate of 100 versus 1000 paragraphs remains.

Q22, answered by the user on 2026-10-24, is "Apply the measured-memory policy (Recommended)". It extends Q18 to the reopen, identifier, and direct-body caches. Each layer and the combined footprint are measured on otherwise equal release builds. RSS deltas are not summed into a combined figure. No cap is chosen. The donor 68 MiB figure is not accepted. Codex root approved this extension on 2026-10-24.

Q23, answered by the user on 2026-10-24, is "Use the added flat and linear gates (Recommended)". The flat set is 73 calls under the Q20 bound. Five calls, `Cell.replace_text`, `Document.set_picture_size`, `Document.add_picture`, `Document.move_content_control`, and `Document.move_comment`, use a separate bound at 250 and 1000 paragraphs: large is at most 5 times small plus 5 ms. Under that historical Q23 contract, `Run.add_picture`, `Cell.add_picture`, and `Cell.merge` were 252 residuals. Codex root approved the refresh2 extension on 2026-10-24. Q24 moves `Cell.add_picture` into the current 79. The current residuals are `Run.add_picture` and `Cell.merge`.

Q24, answered by the user on 2026-10-25, is `Require all 79 flat-cost gates (Recommended)`. The six calls were not in the historical 73: `Paragraph.replace_text`, `Cell.replace_text`, `Document.replace_text_at`, `Document.add_picture`, `Cell.add_picture`, and `Document.add_hyperlink_to_story`. The current set is 76 catalogue keys plus the same 3 XML reads, under the existing 100 versus 25 bound of at most 1.5 times plus 5 ms. All 5 A9 linear calls stay at 250 and 1000, including the 2 that overlap, and all 252 stay reported. Codex root approved the refresh4 contract the same day at baseline `d1f42516eb3747442fe4304a6331eab946dc9a0e`. Q1 through Q23 stay answered.

Candidate [PR415](https://github.com/tensorbee/rdocx/pull/415) at 2839e22c14f96aeaeab5245581b5681509774559, candidate [PR417](https://github.com/tensorbee/rdocx/pull/417) at bdf49f0005d1d15078b76b5da83c5f3e2b8cce12, and candidate [PR418](https://github.com/tensorbee/rdocx/pull/418) at dba496fcd8b4d482995a23ab81d27ad2bfcbf5e7 stay unmerged. They are not accepted code. The historical PR415 pin 0fbf3e96709198dbd01b9e810181109d106d9f68 remains the F-X266 record. Candidate [PR419](https://github.com/tensorbee/rdocx/pull/419) at 9916bcdc01bc4acc065ae45afa8bd8ae07a2d30c and candidate [PR420](https://github.com/tensorbee/rdocx/pull/420) at 37851676af3e82a0500c4743ef86da417950d2c3 are own increments on that chain. They stay unmerged and they are not accepted code. Actions run 40092396584 on the PR419 head failed Word fidelity because the LibreOffice 26.2.5.2 download hit TLS CERTIFICATE_VERIFY_FAILED before a comparison. That log is donor evidence only. A green PR420 check is not a PR419 pass. A later run 40103891571 on the same PR419 head concluded success, including Word fidelity job 120901503513 and CI gate job 120914750403. That later run stays donor evidence and is not local acceptance. Candidate [PR421](https://github.com/tensorbee/rdocx/pull/421) at ab038a21bb88a38d46c8f640587c3a20b57f6770 is the own increment after the PR420 head. It has 7 commits and 10 paths. Its own diff SHA-256 is 50c390ff8038d69b95d19510122ab51d2fd3c37b30f5b5d79a89dc610f805e35. It stays unmerged and it is not accepted code. Its checks were incomplete at cutoff 2026-10-24T17:02:28Z. Candidate [PR422](https://github.com/tensorbee/rdocx/pull/422) at cf7bf55edfab1e0617f6fe35810355cb02126018 is the own increment after that PR421 head. The chain is linear and has 5 commits. The compare is ahead by 5 and behind by 0. The merge base is the PR421 head. The 5 paths are `README.md`, `crates/rdocx-py/tests/test_core.py`, `crates/rdocx/src/document.rs`, `docs/hld/03-architecture.md`, and `scripts/readme_doctests.py`. The own diff is 60325 bytes and its SHA-256 is ee0a8ce239fafea714c7bc1a49601fab4f2c864c3931b8ff4c98c3fb9dce189c. Comments and reviews are 0. Nineteen donor check runs completed with success or skip conclusions, and the donor CI gate succeeded. The legacy combined status endpoint records pending. That field is literal and is not acceptance. The candidate stays unmerged and it is not accepted code. Final own-union fidelity stays mandatory.

### F-X269, Qualify PowerPoint shadow falloff and wipe paint domains
**Sprint**: S98
**Size**: M
**Depends on**: F-X267
**Test gate**: regression

Pending. Native PowerPoint16.114.1 shadowed rectangle controls expose a static shadow falloff/foreground geometry difference and a soft-wipe effect-domain difference. The existing shadowed source, lossless native PDF, movies, strict sample failures and alpha profiles remain under `/private/tmp/s954-q26-supplemental-native-analysis-v1` and `/private/tmp/s954-q26-wipe-factor-analysis`. Plain animation qualification in S95.4 does not qualify those shadowed samples. Preserve the original thresholds and source identities. Compare native static shadow geometry and alpha falloff separately from the wipe's expanded paint domain, using independently captured native evidence and meaningful transformed/overlapping shadow controls. No fitted pixel offset, source-bound replacement oracle or changed foreground cutoff may stand in for the cause. The future design must establish exact paint bounds and effect composition before implementation. It must also qualify held entrance-wipe composition with subsequent opacity and exit operations. The native one-literal hold/remove experiment demonstrates that the held filter can mask later properties. S95.4 isolates that lifetime in its fixture and preserves both exact source captures rather than claiming a product repair for the held combination. Size M is provisional and requires reassessment at design. No implementation or acceptance credit is assigned here.


### F-X270, Prepare Word 0.16.4 and PowerPoint 0.14.4 patch releases

**Size**: L
**Depends on**: F-X263
**Test gate**: release regression
**Spec reference**: `10-bindings-spec.md`, Packaging and CI, and `15-build-and-toolchain.md`, Packaging, Publishing, Release process and CI job matrix.

Prepare the user's requested post-S95.4 Rust, CLI and Python releases within the retained Word0.16.x and shared/PowerPoint0.14.x lines. Select fresh absent0.16.4 and0.14.4 across the exact seven and fifteen Rust packages, matching Python distributions and remote tags. Preserve already published0.16.3/0.14.3 changelog sections exactly and place only S95.4 additions in the new family sections, with explicit approved Arc source-break migration and native, private-input and performance limits. Align current manifest carriers, internal pins, lockfile, package metadata, README evidence and current policy assertions without rewriting historical version controls or the separate nonpublished WASM boundary.

Preparation adds no product API or algorithm. Require actual current-source22-package verified dryrun below10MiB, accurate README inventories/examples, actual build-only wheels.yml jobs and exact downloaded CLI/wheel/sdist qualification, host CLI version checks, Python3.9/3.12 installed priority calls and strict3.12 typing/stub checks. Existing product/native/performance/memory evidence remains applicable only through an explicit reviewed version-only source and consumer analysis. All eight product stories' final criteria, including Cell.add_picture, remain mandatory and block completion. A reviewed clean canonical sprint source-availability checkpoint may push only this sprint ref to run the named hosted build-only jobs, with publication jobs skipped. Only close-sprint merges. Subsequent release commands require fresh mutable preflights and separate approval at the exact reviewed main SHA, shared/PowerPoint first.


### F-X271, Restore pinned viewer downloads and planning policy

**Sprint**: S96
**Size**: M
**Depends on**: none
**Test gate**: regression

Restore the exact LibreOffice 26.2.5.2 oracle for Linux and macOS CI without upgrading the viewer, weakening TLS/checksums, skipping gates or silently changing executable identity. Current stable URLs return 404before Test, MSRV, Word fidelity and rpptx installed tests. Official old-release HEAD candidates return200but are not authenticated archives. Verify actual platform bytes, safe bounded extraction and executable version against retained independent pins before switching retrieval. Preserve failed CI logs. Reconcile the existing hard-coded roadmap policy with the authorized whole-number sprint shift, and keep metadata/classification policies meaningful. Scope is tooling/policy only. Source scripts and workflow changes belong to later implementation, not the analysis intake. Require current-head CI successors to run the previously blocked gates.

The oracle-tooling boundary also requires explicit shared enabled-kerning policy in the five generated script fixtures. Preserve their text, fonts, language, direction, geometry, complete accepted-copy path, exact oracle identities and existing SSIM/coverage and bidi gates. Word absent, zero, threshold and inheritance behavior retains its separate K1 controls and native qualification. This alignment does not authorize a Word default change or a successful verdict for earlier failed fixtures.

### F-X272, Preserve existing revisions during document comparison

**Sprint**: S96
**Size**: L
**Depends on**: F-X229, F-X230, F-X245
**Test gate**: regression

Finish every criterion of Issue 425 using the current own commits of PR 427, not its stale base or donor archive measurements. Preserve unchanged existing revision owners byte for byte, allocate new ids without collisions and add the new reviewer's changes elsewhere across body and related stories. CLI counts only newly created revisions, with binding/stub behavior aligned. Prove author-filtered accept/reject reconstruct both inputs while retaining the first review. Cover no-op, ignored stories/comments, tables/controls, headers, notes, section changes, comment graphs, moved/deleted owners and late atomic refusal. PR 427 still refuses changes to a revision-bearing owner. Implement those required cases or explicitly meet the issue's documented-limitation plus usable-workaround alternative before closure. The contribution calls this Combine-like preservation, while Word Compare uses accepted-view semantics. Verify that compatibility fact before approving the bounded policy. Ignored stories retain their current id-seeding exclusions, so do not claim global id uniqueness from compared-story allocation. No blanket Word Compare parity follows from the supplied positive. Preserve S95.4 physical/live-owner and package-cache invariants. Full native/installed and composition acceptance stays due.

### F-X272a, Compare and resolve footnote ownership and lifecycle

**Sprint**: S96
**Size**: L
**Depends on**: F-X229, F-X230, F-X245
**Test gate**: regression

Deliver the complete already admitted Issue430 contract as a child of F-X272.
Cover all five issue rows within all45acceptance rows and14evidence gates:
normal-note identity, added/removed referenced definitions, source-preserved
unused/invalid/opaque notes, coherent ignored stories, following-paragraph
alignment, persistent standard-bookmark custody, per-element selectors,
partial-unit atomic refusal, mixed open transactions, settlement cleanup and
accept/reject destination restoration across reopen. Preserve the approved
bounded unchanged prior-revision owner policy and all existing public APIs.
The one-release Q-A430-28 native exception remains unproved, never passed.
The separately user-approved Word-save carry assigns only the observed note-plus-body-text and mixed-author native gaps to pending S96.1 F-X287. The original45A/14G requirements remain repair acceptance and Issue430 stays open. All other native and product gates remain unchanged.
Its actual completed LOCAL checkpoint may supply F-X277b and F-X280b only
for their specified note identity and reserved custody prerequisites. Whole
F-X272 and umbrella completion still require all actual final acceptance.

Use existing comparison, allocator, resolver and staged-package APIs on the
reviewed clean claim Base. No new C1 carrier API is a prerequisite. C1 and this
child use separate worktrees, then require serial semantic reconciliation and
final combined qualification. Any actually required unfinished operation is a
real blocker, not permission to weaken a case. The parent cannot complete or
unblock F-X277/F-X279/F-X280 until this child and its own C1 work satisfy their
actual gates. Splitting adds no issue scope, aggregate effort or review passes.

### F-X273, Repair header body clearance and complete TOC navigation

**Sprint**: S96
**Size**: L
**Depends on**: F-283, F-X264
**Test gate**: differential

Finish Issues 424 and426 using PR 428 as partial input. Keep variant-selection refactoring, geometry behavior and navigation behavior separately labelled. Clear body layout against the actual selected header/footer extents, including paragraph spacing and the logo/table reproduction. Pin primary semantics and independently qualify positive/negative margins, first/even/default/blank variants, flow versus floating table/frame owners, anchors, borders and notes with Word. Pinned LO is additional evidence, not a replacement for promised native behavior. Preserve furniture geometry and recalculate body height, page count and TOC page targets. Give every physical source paragraph qualified navigation facts while distinguishing placed versus unplaced vertical-merge continuation/deleted-row content. Rebuild all supplied TOC switch combinations through Rust, Python and CLI without stale-fact bypass. Include placed headings, nested tables, styled unplaced headings and adjacent STYLEREF/outline consumers. The donor spacing mismatch and no-outline-switch styled-heading failure remain explicit incomplete acceptance until repaired or separately dispositioned. Run actual current-source native geometry/cache/PDF/PNG and combined comparison/page-format controls. Never close on the partial donor fixture alone.

### F-X274, Honor section and field page-number formats

**Sprint**: S96
**Size**: M
**Depends on**: F-X273
**Test gate**: differential

Resolve uncovered Issue 423without inventing a contribution or silently adding a public authoring API. Read preserved pgNumType format alongside restart values and use a common section/field formatting policy in layout, header/footer rendering and explicit page-field cache updates. Before design approval pin ECMA 17.6.12 and ordinary PAGE field-format switch precedence, explicit absence/unknown-format handling, roman bounds and alphabetic rollover. Qualify decimal, lower/upper roman, lower/upper letters, repeated section restarts, all selected header/footer variants and explicit switches. The original four-page file must display i,ii,1,2in native Word, saved/updated caches, library PDF text and CLI output. Preserve unknown XML, existing numeric conversion and default decimal behavior. Prove geometry and rebuilt TOC targets remain coherent with F-X273 after save/reopen. Unsupported imported states stay preserved and diagnostic, never guessed as successful parity.

### F-X275, Prepare Word 0.17.0 and shared/PowerPoint 0.15.0 with strict SemVer gates

**Sprint**: S96
**Size**: L
**Depends on**: F-X270
**Test gate**: release regression
**Spec reference**: `10-bindings-spec.md`, Packaging and CI, and `15-build-and-toolchain.md`, Packaging and Release process.

Prepare the explicitly approved post-S96 Word0.17.0andshared/PowerPoint0.15.0Rust, CLI and Python families. Align current manifests, internal pins, lockfile, package identities, README evidence and current policy assertions. Preserve published notes and F-X270history. Enforce complete numeric compatible/yanked/equal published baselines with pinned native API checks and external compiler canaries. Initial new-minor applicability and migration limits stay explicit. Prepare the validated narrow0.14.3reporter workaround and a separately held optional only-OPC.4yank candidate, without promising a universal compatible .14patch. Add family-only notes with authenticated credits and supported/refused boundaries, without inventing PowerPoint product changes.

Require the actual final-source22-package verified dryrun below10MiB, current README measurements, reviewed build-only wheels jobs and exact downloaded artifacts, host CLI identities, installed Python3.9/3.12priority calls and3.12typing/stubs. All F-X271through274final criteria remain mandatory in one common integrated union. Formal start dependency is the completed F-X270 machinery, without using a local checkpoint to waive F-X271actual hosted acceptance. The existing validated F-X271source-availability route may expose only the clean reviewed canonical sprint source for actual normal CI and build-only qualification. Publication is separate after close-sprint and requires final exact-main approval for each family, shared/PowerPoint first. Implement the strict release gate in existing workflow/script/command carriers. No new product API, source file or npm publication is included.


The strict gate uses the existing `release-semver` subcommand, native producer
jobs, fixed signed packet subjects and independently acquired current sprint
authority. Execute, exact-row reuse and frozen evidence consumption are
separate modes. The existing wheels consumer requires completed CI and fresh
selected-family publication preflight. Local implementation or synthetic tests
do not satisfy the required actual three-host and final hosted acceptance.

### F-X276, Complete rpptx fit, table rows, fit text, Markdown and slide indexing

**Sprint**: S96
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: `08-rendering-spec.md`, Read-only fit and count consumers, and `10-bindings-spec.md`, Python colour inputs and live font formats, CLIs and Presentation semantic text export.

Complete Issue 431 and PR 438 final outcomes for rpptx fit reports, grown table rows, plain fit text, Markdown spacing and slide indexing. Historical PR head `653053058a9a9c6647732179219f40ed2725caba`, captured 2026-10-31T15:01:27Z. Duplicate shape id and notes placeholder idx report the whole deck, name each unassessable frame and why, resolve the notes placeholder by type, and `validate` prints the duplicate as a sentence. Python `ValidationIssue.message` must equal CLI Display. A cell whose row grows but the table stays on the slide is not an overflow or has a distinct status, while a table that runs off is still an overflow. Fit text names each frame by shape and cell, prints child paths as plain indices, prints context or lists shared frames once with zero exact repeats. Markdown preserves single inner spaces, uses `&#32;` only where Markdown would drop or merge a space, escapes punctuation only where it could start syntax, and keeps a repeated space entity across runs and run boundaries. `prs.slides.index(slide)` returns the zero-based position and raises `ValueError` for a slide of another presentation.

Rider debt stays explicit: actual rpptx CLI and Python calls, render and PDF for fit and Markdown, hash unchanged and README measurements recorded once by the single final owner. No native PowerPoint claim follows unless separately qualified. Historical donor limitations, including per-run escaping, run-boundary `&#32;` and a notes fix that is fit measurement only, are named residuals, not desired behavior. Provider edges are none. Clean Base is mandatory before claim. F-X276 preparation V4 was accepted by the Codex preparation pass2 as a basis for later canonical design adoption, subject to normal contract approval and a clean-Base claim. That acceptance is not implementation, microscope or feature acceptance. No canonical design, approval or claim follows from this intake. Eventual implementer Grok, with owner '-' until an actual claim.

### F-X277, Complete Word-like markup for equations, notes, links, cells, numbering, TOC and replace

**Sprint**: S96
**Size**: L
**Depends on**: F-X272, F-X277a, F-X277b, F-X277c. Parent rollup, no product source lease
**Test gate**: regression
**Spec reference**: `03-architecture.md`, physical story and note ownership, `04-opc-and-packaging.md`, note parts and package markup, and `10-bindings-spec.md`, Native Word facade stability.

Complete Issue 432 and PR 441 final outcomes for Word-like written markup. Historical PR head `aca195c4412f65cfc497a955b34a3e52efd3e2e7`, captured 2026-10-31T21:11:35Z. The earlier R3 head `54e5351efd443faac6e1e21ffd351a0b68fc0985` is historical only. Every `m:rad` written by `add_equation` holds `m:deg` after `m:radPr`, empty for a square root. A note number run has `w:rPr` before the note reference, the notes part holds separator and continuation-separator notes, and a space separates the number from the text. Links written by `Paragraph.add_hyperlink`, `add_heading_hyperlink`, Markdown with a template and HTML carry `w:rStyle Hyperlink`, with the built-in style added when missing, or at least colour and underline, including the low-level Rust publishers. An empty cell's lone empty paragraph is not carried into the merged cell, and second-empty and first-empty give one paragraph while both-with-text keeps both. Cells made by `insert_column` and `add_row` get the source cell's `w:pPr` and run properties of its paragraph mark, including `w:jc center` and `w:b`. A numbering definition id returned by `add_numbering_definition` stays valid for the life of the document. `rebuild_toc()` fills a TOC that `insert_toc()` wrote before the document had headings, in both orders. Replacement and text agree on what is searched, charts are left alone, count 1, the CLI accepts `--expect 1`, and cache and workbook agree.

Completion edge F-X272 remains mandatory for this umbrella. Child implementation prerequisites follow their operative contracts, including F-X277b's actual completed LOCAL F-X272a checkpoint. Do not manufacture completion or use an oracle-only pending gate. Residual R-A277-7 foreign single-paragraph TOC stays with F-X277c. Authored note spacing and hyperlink changes require actual regression and final composition evidence. Attribute every intentional hash/pixel delta at the exclusive final union gate, without inventing an unnamed fifth key.

Split ownership: F-X277 is the completion umbrella. A277-1 belongs wholly to F-X277a. A277-2, A277-3 and A277-6 belong wholly to F-X277b, using its actual F-X272a LOCAL checkpoint. A277-4, A277-5, A277-7 and A277-8 belong wholly to F-X277c. All children and the parent retain their actual original design-peer history. Root affected final audit does not create a fourth peer. F-X280's umbrella retains its full parent barriers. F-X280b follows its actual completed LOCAL child-provider chain. The parent estimate is historical aggregate effort and is not added to child implementation effort.

### F-X277a, Emit authored radical degrees and preserve imported absence

**Sprint**: S96
**Size**: S
**Depends on**: none
**Test gate**: regression
**Spec reference**: `03-architecture.md`, OfficeMath ownership and raw-boundary publication, and `10-bindings-spec.md`, native equation conversion and Python `Paragraph.add_equation`.

Own exactly Issue432 A277-1. New square roots contain an empty `m:deg` immediately after `m:radPr`, with `degHide`1. Nth roots retain their degree. Imported missing degree stays missing, imported missing radical properties retains the existing `degHide`0 normalization, and opaque imported children retain their exact bytes and existing slots. Exercise direct grammar, native LaTeX/MathML, native paragraph publication and actual Python publication through save/reopen. Official SDK3.0.1 Radical metadata pins `radPr`0..1, `deg`1..1, `e`1..1 in sequence. Imported preservation does not assert validity of an imported missing-degree radical. No new public API. Childa does not consume or complete F-X272. Final SDK, raw-preservation, installed binding, normal CI, packaging and deterministic-font hash riders remain with the integrated owner. Native radical drawing remains the original pending residual.

### F-X277b, Complete Word-like notes, links and numbering

**Sprint**: S96
**Size**: L
**Depends on**: F-X272a, actual approved genuine LOCAL notes provider checkpoint
**Test gate**: regression
**Spec reference**: `03-architecture.md`, physical story and note ownership, `04-opc-and-packaging.md`, note parts and package markup, and `10-bindings-spec.md`, Native Word facade stability.

Own exactly original Issue432 A277-2, A277-3 and A277-6. Preserve authored note
order, special records, leading space and imported raw-part custody, authored
hyperlink style and missing-definition publication, and live numbering identity
through output, normalizing assignment, signing and real same-document reopen.
Use existing baseline APIs plus the integrated notes classification provider.
Separate worktrees isolate this work from unfinished C1. Serial semantic
reconciliation and final C1 normalization/native/schema/installed/hash riders
remain mandatory. No radical, cell, TOC or replacement scope belongs to B.
The F-X277 umbrella still requires F-X272 and all three children. Original
review history and allowances remain unchanged. Its approved completed LOCAL
A277-2 checkpoint may supply F-X280b's authored-note prerequisite, with final
C1 and all native/schema/installed/hash riders retained.

### F-X278, Complete Word rendering fidelity and font policy

**Sprint**: S96
**Size**: L
**Depends on**: none
**Test gate**: differential
**Spec reference**: `08-rendering-spec.md`, Embedded face selection across exports and Native Office font consumption, and the tables, indent, borders, row-split, automatic-colour and Wingdings sections, plus a distinct `10-bindings-spec.md` font-policy subsection.

Complete Issue 433 and PR 440 final outcomes for Word rendering fidelity and font policy. Historical PR head `94b8c9f15c62de00e355208ed590a7100e8263c1`, captured 2026-10-31T16:09:30Z. Word-made TOC entries with Hyperlink run style are drawn in TOC paragraph styles, black and not underlined. `w:firstLine` and `w:hanging` are one first-line-indent property, and the most specific level that sets either decides, with all four cases at 72 pt. A TableGrid table whose own `w:tblBorders` set all six edges to none is drawn with no ruled line, while the style-only table keeps 3 plus 3. `w:vAlign` does not change where a row breaks, and the row starts on page 1 and breaks within one line of the no-vAlign case. Automatic-colour text is white on black and navy, black on white. Wingdings 2 bullet U+F0A1 maps to a Unicode square, or is reported, like Wingdings and Symbol. Every entry point resolves fonts the same way for the same folder. Omission uses the bundled set. Explicit system fallback is documented and opt-in in CLI and Python. Caller fonts keep the highest priority. Substitution is reported, and one font and page count per folder holds across `rdocx convert`, `to_pdf`, `page_count` and `layout`.

A278-7 remains unmet. Q-S96-07 is answered, so the font-policy choice no longer blocks it. Provider edges are none. Clean Base and F-X274's reviewed engine source are resource bases, not formal providers. HLD08 and a distinct HLD10 font-policy subsection are added. Hash baseline moves 14 automatic-colour entries. F-X273 and F-X274 affected output evidence is re-run in the final union.

### F-X279, Complete comment ranges, comparison, revisions and insert_document

**Sprint**: S96
**Size**: L
**Depends on**: F-X272, F-X279a, F-X279b, approved contract for design, actual provider completion for implementation
**Test gate**: regression
**Spec reference**: `03-architecture.md`, comment graph and comparison identity, `04-opc-and-packaging.md`, comment parts and package revisions, and `10-bindings-spec.md`, Native Word facade stability.

Complete Issue 434 and PR 444 final outcomes for comments, comparison, revisions and insert_document. Historical PR head `fac363eb9701918ad0d9d6672e386921506b7c02`, captured 2026-10-31T17:23:44Z. After `reply_to`, the reply id has its own range start and end covering its parent's text and a reference after its parent's, and `reply_to` and `rdocx comment reply` take initials. `w:comments` root declares `mc` and lists `w14` in `mc:Ignorable`, each comment's first paragraph uses CommentText and opens with CommentReference plus `w:annotationRef`, both styles are defined when missing, and `commentsIds.xml` is optional. Two paragraphs with the same text and formatting compare equal whatever their run boundaries, with zero revisions at every granularity, and a real word edit gives one deletion and one insertion at word granularity across fields, tabs, drawings, markers and hyperlinks. Each revision record in Python and `--json` carries its text, and each kind has one snake_case spelling across both surfaces. After `insert_document`, B's paragraphs resolve to B's font and size through a renamed style, a style carrying B's defaults, or direct formatting, with the three cases agreeing. With the default policy, each inserted document's lists keep their own numbering, 1, 2, 1, 2, 1, 2, MAY reuse an equal abstract definition and MUST keep instances distinct, including the Rust default.

Provider edge F-X272: design may use the approved comment-graph and comparison contract, while implementation requires actual provider completion, including an actually approved and passed genuine local provider checkpoint where the workflow allows one. Issue430 footnote lifecycle and following-paragraph alignment rows are preserved. HLD03 and HLD04 are assessed. The story declares its hash delta or unchanged. Rust `insert_document` defaults and list behavior must be resolved rather than left at donor behavior.

Operative split: parent has no product source lease and waits all children plus F272. A279-4 wholly A, A1/2/3/5/6 wholly B. Native comment new-candidate gate unchanged, no provider credit or review-cap reset.

### F-X280, Complete validation and damaged-input refusal

**Sprint**: S96
**Size**: L
**Depends on**: F-X277, F-X272, F-X280a, F-X280b and F-X280c. Original providers and all child completion gates retained
**Test gate**: regression
**Spec reference**: `04-opc-and-packaging.md`, duplicate ZIP refusal, XML 1.0 open refusal, bookmark ids and stored-package validation, and `10-bindings-spec.md`, `rpptx::validate_presentation_file` and Python validation.

Complete Issue 435 and PR 439 final outcomes for validation and damaged inputs. Historical PR head `7c4b5cf879014247ee370653537f9fa9745721d3` from the 18:26:06Z capture. The reviewed re-authenticated captured head `1e8e5a98c7177117ebca917e343264bc74176493`, updated 2026-10-31T18:29:26Z, supersedes it for source coverage. CI belongs only to the exact captured head and is not acceptance. `rdocx validate` exits non-zero on schema faults for order, unknown element, enum, required attribute, negative extent and `m:rad` without `m:deg`, naming the part, while the base document validates. Each dangling reference exits non-zero naming the part and dangling id for picture blip, header reference, footnote reference and `w:t` inside `w:del`, and `validate` fails every file `rdocx.Document()` refuses. Both validators exit non-zero on a malformed `docProps/app.xml` and a ZIP storing a part twice, naming the part, and on open both libraries refuse a duplicate entry name or warn and say which copy they read. `rpptx validate` exits non-zero on unknown element, missing required `name`, misordered `presentation.xml` children, missing content type and short table row, naming the part, while the base deck validates. `validate` reports a part holding U+0001 as not well-formed, and opening fails naming the part for both libraries and both `word/document.xml` and `ppt/slides/slide1.xml`, while well-formed opaque content remains verbatim and is never rewritten to `_x0001_`. Two bookmarks sharing a `w:id` open and render in the same part and across body and header, `validate` may report the duplicate, and a save may renumber the pair without weakening Issue430 ownership or collision rules. `add_textbox` and `add_shape` raise at the call for a negative width or height, and nothing is written, while zero extent stays allowed.

Provider edges F-X277 for note run order and F-X272 for bookmark and footnote identity and Issue430 ownership: design may use the approved contracts, while implementation requires actual provider completion, including an actually approved and passed genuine local provider checkpoint where the workflow allows one. HLD04 and HLD10 are added. Hash unchanged.

### F-X280a, Refuse negative authored shape sizes before publication

**Sprint**: S96
**Size**: S
**Depends on**: none
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md, ShapeCollection authoring/owner atomicity, and 01-glossary.md, EMU.

Own original Issue435 A280-7 only. One private sized_transform guards textbox, styled preset and actual crate-private unstyled preset additions before append. Negative width or height refuses with existing native InvalidShapeMutation and Python RpptxError. Zero shape dimensions and negative positions remain accepted, table positivity and connector geometry unchanged. Compare package bytes, source identities and Python held handles after failure, save/reopen accepted controls. Existing carriers only, no new public API/module/source file. Inherits all three used design peers and original final integrated riders. Root approval and exact metadata/path exception pending.

### F-X280b, Complete validation and damaged-input refusal

**Sprint**: S96
**Size**: L
**Depends on**: F-X272a and F-X277b, actual approved and completed genuine LOCAL child-provider checkpoints
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md, package/validation contracts, and 10-bindings-spec.md, validation APIs.

Own original A280-1/2/3/5/6, Word validation, both-family shared OPC duplicate/open refusal and bookmark criteria/residuals. F-X280a owns A280-7 and F-X280c owns A280-4. C does not complete shared open policy, and final duplicate/open composition remains due. Use the completed child prefixes only for actual signed-note/custody and authored-note provider behavior. Both source integrations must precede the clean claim Base. Preserve complete peer lineage and all final C1 open/error/resource/snapshot and both-family OPC/C-file composition gates. Existing reviewed Display policy stays authoritative. The parent F-X280 rolls up all three children and all seven original criteria, with no second implementation or added effort estimate.

### F-X280c, Validate stored PresentationML packages through the public file route

**Sprint**: S96
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md, original XML/package validation, 06-presentationml-model.md, root/shape/table structure, and 10-bindings-spec.md, validation consumers.

Own original Issue435 A280-4 completely: all six stored faults, valid controls, public validate_presentation_file, CLI/help and unchanged Python parsed-model Display messages. Existing OPC APIs and error variants suffice. Validate original indexed unique source identities, including raw metadata unavailable through package.parts, without serialized zip_entries as evidence. Do not add duplicate/open policy or a central-directory scanner. B retains original A280-1/2/3/5/6, all Word providers and both-family duplicate/forbidden-open obligations, including final composition through this file/CLI route. A remains original A7. Parent retains all completion/final gates. Existing files only, three used design peers, Root affected audit and exact hunk/metadata/path readiness pending. No new aggregate effort estimate or scope.

### F-X281, Complete picture, chart, export and layout fidelity

**Sprint**: S96
**Size**: XL
**Depends on**: none
**Test gate**: differential
**Spec reference**: `05-drawingml-model.md`, chart title and series values, `07-inheritance-and-resolution.md`, the master-placeholder chain, `08-rendering-spec.md`, EMF, PNG, chart formats, hidden shapes, ActualText and placeholder inheritance, and `10-bindings-spec.md`, export APIs and the additive chart table.

Complete Issue 436 and PR 442 final outcomes for pictures, charts, exports and layout. Historical PR head `745504503af4c3cdae724d3d66f1d9ecf34d037d`, captured 2026-10-31T16:22:37Z. EMF pictures are drawn, or until supported both libraries report the undrawn picture with a diagnostic naming the unsupported format, not a missing relationship, including the rdocx diagnostic gap. An interlaced Adam7 PNG renders like its plain copy in both libraries, with the same red pixel count, no other colour and no diagnostic, and an undecodable picture is reported as such. A bar, line or area chart with a third `c:axId` is read and drawn, ignoring an axis id that names no axis. Every script number format draws the chart with no placeholder, and an unsupported format falls back to General for labels with a diagnostic. A chart is exported as at least its title when one exists and a table of categories, series names and values in `export_markdown`, `export_html`, `to_markdown`, `to_html`, `rpptx convert --to md` and `html`, and `rdocx convert --to md` and `html`. Shapes and groups with `hidden="1"` are not drawn in render, PDF or handouts, on slides, layouts and masters. Each word of an rpptx PDF extracts with its own box, with no `/ActualText` on spans whose glyphs map through ToUnicode, or one per span holding that span's own text, including bidi-reordered lines. The right column of the default Two Content layout starts at the same height and is black in render, CLI and PDF.

Provider edges are none. F-X276, F-X278 and F-X280 are resource predecessors. Clean Base is mandatory. Reject `HtmlInput::charts` as a public field and use an additive API that keeps external `HtmlInput` literals compiling. Table-cell, header, footer and text-box charts remain named consumer-map residuals, not promoted criteria. The exported value `1150` is required. The `General` number-format token is separate and remains supported. HLD05, HLD07, HLD08 and HLD10 are added. Hash unchanged. F-X273 and F-X274 affected evidence is re-run in the final union.

### F-X282, Bound edit cost across styles, body and cells

**Sprint**: S96
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: `03-architecture.md`, staged clones, styles sharing and package part identity, `10-bindings-spec.md`, Word checked XML owner authority, and `12-testing-strategy.md`, the F-X268 performance gates.

Complete Issue 437 and PR 443 final outcomes for edit cost across styles, body and cells. Historical PR head `6dc9ed82a3c8257e187c26de8060389d472f8060`, captured 2026-10-31T16:56:34Z. `run.text`, `try_replace_text`, `add_row`, `clone_row` and a cell paragraph setter cost at most 3 times more with a 419 KB styles part than with a 6 KB one, and the equal-model flush risk is proved or explicitly refused. A setter on a cell paragraph or run costs at most 3 times more in row 40 than row 1, and at most 3 times more with 2000 body paragraphs than without, measured at the issue script boundary: the cell-place check is cold with three calls and the first included, and the body check is warm with one untimed call on each document. Warming the cell-place check is rejected because it weakens the reported first-operation cost contract, and counter evidence may complement but not replace the timing row. Filling a table cell by cell is flat per call, at most 2 times from 30 to 120 cells.

Provider edges are none. Clean Base and the F-X272 measurement base are resource bases. HLD03, HLD10 and HLD12 are assessed. Hash unchanged. Q-S96-16carries numerical performance qualification to S96.1 F-X285. Current correctness, saved bytes and hash49remain release gates. Original numerical criteria below remain unchanged for that successor.

### F-X283, Bound whole-cell setters and Python open-replace-save cost

**Sprint**: S96
**Size**: L
**Depends on**: none
**Test gate**: regression
**Spec reference**: `03-architecture.md`, staged edits and package identity, `10-bindings-spec.md`, Word checked XML owner authority and live handle routes, and `12-testing-strategy.md`, performance strategy.

Complete Issue 445 and PR 443 final outcomes for whole-cell setter cost and the Python open-replace-save cost. Issue445 body SHA-256 `60e20b2e1ca33a3ff0829d10dea13e973d61278f6c6f769a90503c28e32750c1`, captured in the non-atomic Task07 window 2026-11-01T09:17:25.616049Z to 2026-11-01T09:17:27.432844Z. PR443 moved to `7b3dcd0e4a3f89c4ecc7b88718c68a9a58159ad8`, body SHA-256 `597097f97b237401ddd048147e39962d2e4ebbbdeb9f652b6d8f3d8ec4bcabe4`. CI at that head is unknown. Earlier heads, dates and pins stay historical. No source is accepted from PR443.

Case 1 retains the exact 20 by 5 table, 100 cells set once sequentially, bodies 0, 500 and 2000, and no invented warmup. `Cell.text`, `Cell.vertical_alignment` and `Cell.shading` each require a distinct PASS at 2000 below 1.0 ms and at most 1.5 times the empty-body cost plus 0.05 ms. Case 2 retains 4000 paragraphs of three runs each, a bold prefix, a normal middle and an italic end, water every fourth paragraph, and 1000 replacements. Python `Document.open` plus `try_replace_text` plus `save` must cost at most 1.2 times the same-build CLI including subprocess start. Three paired trials select min(python) as the lexicographic total, opened, replaced, saved tuple by total, and compare min(command), never minima of independent stages. It qualifies an actual Linux x86_64 release wheel and matching CLI, not donor acceptance.

The separate `Paragraph.text`-in-cell observation stays in the consumer and regression work list without an invented numeric criterion. The other `PyCell::edit` setters `width`, `set_border` and `set_margins` get correctness coverage, not unrequested timing promises. Held live handles, first-handle activation, mandatory open checks, atomic failure, tracked/comments/notes and saved bytes remain design obligations. The updated PR443 explicitly leaves `Cell.text` failing and case 2 upstream. This is a genuinely additional story, not an F282 repair-cycle reset. The existing 44 A-ID rows and F282's original three A-IDs and exhausted design peers remain intact.

Provider edges are none. Clean Base is mandatory. Shared facade, binding and HLD files make F-X283 a resource serial after F-X282, not a formal provider edge. HLD03, HLD10 and HLD12 are assessed. Hash unchanged.

### F-X277c, Complete cells, authored TOC and chart-excluding replacement agreement

**Sprint**: S96
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: 03-architecture.md table/TOC/search and 10-bindings-spec.md Native Word facade stability.

Operative second split: C owns original A277-4,5,7,8 completely. B retains only A277-2,3,6 and F272. This ownership overrides inherited B ranges and checklist rows. C retains authored TOC scope and foreign single-paragraph residual, plus WHOLE actual text/report/replacement agreement including text boxes. The stale inferred CLI mismatch is not evidence or a waiver. Parent waits all three children and F272, F280 barriers unchanged. All three design peers remain exhausted. C is draft until Root affected final audit. Worker HLD impact is narrow HLD03/HLD10, notes HLD04 remains B. No new source/provider completion or baseline allocation follows.

### F-X279a, Expose owned revision text and one kind vocabulary

**Sprint**: S96
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: HLD03 owned revision projections, HLD10 Revision/StoryRevision/Python/CLI snapshots.

Own complete original A279-4 including exact text rules, all eight kinds, constructor omission defaults and native/Python/CLI consumers. Existing tree/source context only, no unchecked helper/quota. Draft until Root affected final. Existing design peers exhausted, implementation cap unchanged.

### F-X279b, Complete comments, comparison and insert_document

**Sprint**: S96
**Size**: L
**Depends on**: F-X272
**Test gate**: regression
**Spec reference**: Original F279 HLD03/04/10 comment/comparison/import contracts.

Own complete original A279-1,2,3,5,6, P1/P2 composition and mandatory new-candidate native comment gate. A279-4 belongs wholly A. Preserve original final union, provider and review-cap obligations. Draft until Root affected final.


### F-X279c, Author comment markup and styles without changing reply ranges

**Sprint**: S96
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: HLD03 Shared Word document operations. HLD04 Part naming and Package integrity, comment creation and preservation. HLD10 Native Word facade stability and Python API shape.

Own complete original A279-2/C2 comment markup/styles, original fixed-prefix
writer admission, MC URI/local-name merge and imported preservation. Use the
existing integrated Native comment/style APIs and minimal lower comments
writer/admission hunks. Consume no C1 source/output/budget, comparison or import
provider. Reconcile the separate C1 comments parser/scope hunks at integration.
Fresh native comment-candidate acceptance and all original final riders remain
mandatory. B retains A1/3/5/6, P1/P2 and F272. Parent completion requires A/B/C
and F272. Existing review lineage and caps remain unchanged.


### F-X279d, Author crossing comment replies with initials

**Sprint**: S96
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: HLD03 Shared Word document operations. HLD04 Part naming and
Package integrity, comment anchors and checked publication. HLD10 Native Word
facade stability and Python Word document operations.

Draft complete A279-1 AUTHORING/initials, existing reply shims plus additive
reply_to_with_initials, Python initials keyword and CLI --initials. Preserve
crossing order, unique actual parent range, missing/ambiguous atomic refusal,
save/reopen/remove/resolve and held views. Baseline Native comments/anchor and
binding/CLI APIs predate unfinished C1 and C2. Preserve integrated C2 neighbor
code, without claiming its formal final gate complete. No comparison/import
lease. B retains P1/P2/C6 COMPOSITION and actual F272 prerequisite. On adoption
parent completion requires F272 and A/B/C/D. Original caps and all final/native
riders remain. No approval, claim or provider completion from this registration.


### F-X284, Review performance and memory and rank optimization work

**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: authenticated performance and memory review with a ranked, reproducible worklist.
**Spec reference**: 03-architecture.md ownership and caching, 04-opc-and-packaging.md Source/resource limits, 10-bindings-spec.md actual public consumers, and 12-testing-strategy.md measurement and evidence.

Begin the Optimization Sprint by reviewing the actual released source/artifacts and retained failed/unqualified observations. Separate elapsed timings, structural work, allocations, retained capacity, current/peak RSS and ownership history. Rank bottlenecks and memory costs using repeatable Native/Python/CLI workloads and explicit confidence limits. Produce bounded candidate designs and realistic qualification sequencing before implementation. Existing reports are inputs, not a new passed baseline or permission to skip readers. Q-S96-16carries optimization work without changing safety/API/output contracts.

### F-X285, Complete carried numerical performance targets

**Sprint**: S96.1
**Size**: L
**Depends on**: F-X284
**Test gate**: original complete numerical protocols with source/artifact identity and retained raw observations.
**Spec reference**: 03-architecture.md bounded operations, 10-bindings-spec.md public workloads, and 12-testing-strategy.md unchanged performance protocols.

Own the numerical acceptance carried from F-X268, F-X282andF-X283under Q-S96-16. Preserve79flat/5linear/Issue407andthe exact Issue437/445sizes, cold/warm boundaries, ratios, clocks, aggregation and thresholds. Begin from released-source measurements, including the latest historical76/79snapshot and its reply/Documentpicture/Cellpicture misses. Optimize measured producers without weakening Source/Field/resource, saved output, callbacks or handle publication. Do not retry unchanged artifacts for favorable values or claim that historical passes qualify new source. Retain Issue437/445until their actual criteria pass. Review determines whether concrete children are needed before claim.

### F-X286, Qualify and reduce memory footprint and retained history

**Sprint**: S96.1
**Size**: L
**Depends on**: F-X284
**Test gate**: complete approved A7/Q18/Q22equivalence, calibration, paired RSS/history and lifetime observations.
**Spec reference**: 03-architecture.md retained ownership, 04-opc-and-packaging.md Source limits, 10-bindings-spec.md binding ownership, and 12-testing-strategy.md memory evidence.

Own unfinished F-X268A7/Q18/Q22qualification and the review-ranked memory work. Preserve the concrete omission endpoint registry, actual missing-payload fallbacks, all mandatory identifiers/provenance, Native/Python consumers, ordinary/private calibration, three fresh alternating pairs, raw current/peak units and equal-terminal N/4Nhistory/last-owner release proof. First adopt the precise current-source baseline and openly reconstructed20k6fixture contract in the existing F-X268plan, with full semantic admission/reopen checks. The interrupted debug smoke is not completed qualification. No new RSS ceiling, Source allowance, hidden retained candidates/loans or shadow AST is approved. Preserve every original failed/unperformed outcome. Review determines an honest implementation split before claim.

### F-X287, Repair note comparison after Word-save normalization

**Sprint**: S96.1
**Size**: L
**Depends on**: F-X272a
**Test gate**: differential
**Spec reference**: 03-architecture.md comparison custody, 10-bindings-spec.md normal-footnote comparison and resolution, and 12-testing-strategy.md explicit release exceptions and native evidence.

The approved repair uses V1 standard-bookmark physical custody for newly compared normal-definition additions and removals, with actual P/D provenance and contained current-reference ownership. The emitted provenance id is never a current lookup. Mixed runs isolate only the actual reference while preserving source properties, attributes and neighbors. Legacy orphan markers stay unbound, with operation-specific safe behavior and atomic destructive refusal only where proof is missing under Q-S961-02. Independently derived before/after normal-note and reference-wrapper work retains marker lifetime until actual settlement. Cleanup and collision rewriting preserve enclosed payload by changing only endpoints.

Completed paragraph intervals require zero actual work and retain N with their definition. Only fully selected validated units normalize from live custody, while unselected live binding must survive or refuse atomically. Container loss can retain endpoint-only metadata in a real paragraph or as empty direct main-body pairs of either strict original format. Main-body pairs remain owner-unbound at any valid boundary before final section properties, including after ordinary append. Ordering, namespace closure, collisions and actual zero-body states remain explicit local and final obligations. No invented owner, field, paragraph, part or history is selected.

Preserve the original45A/14G contract, original RC3/native failed receipts and the exact independent Q-A430-28 unproved exception. No guard relaxation, adjacency-based inference, skipped reader, public API expansion or custom metadata part is selected. Local semantic RED/GREEN and Native/Python/CLI agreement do not complete final native evidence. Both new-output Word-save families, both author orders/selectors, max37-character names, actual SDK2019/2021 and the final shared union remain required. Issue430 remains open until those carried requirements are actually qualified. Every failed action preserves its immediate prior state, including earlier successful calls.
### F-X288, Repair seven native ordinary furniture-frame differences

**Sprint**: S96.1
**Size**: L
**Depends on**: F-X273
**Test gate**: differential
**Spec reference**: 08-rendering-spec.md ordinary header/footer frames, furniture placement and same-story wrapping, and 12-testing-strategy.md bounded release exceptions and native evidence.

Pending design and unclaimed. Own only the seven user-approved F273 A3 failures: header and footer margin/omitted/page controls at0.551202pt measured edge error and the explicit-text footer control with off-page frame paint and144pt following-flow difference. Restore affected original native matching requirements with the unchanged0.5pt criterion, exact page/text inventories and qualified fonts. Keep Issue424 open until these requirements are actually qualified. Preserve every original failed observation and its exact source/native artifact identity.

Design must distinguish the small metric differences from the footer placement/wrap invariant. Preserve nominal11pt/16pt source fonts, authored offsets, grouping, actual owner/anchor presence and one coherent prepared rectangle for paint and applicable obstacles. A universal footer clamp, font-size substitution or offset fudge is not approved. Include a different invariant discriminator and preserve previously qualified page-offset and same-story controls. Do not broaden general body-frame or drop-cap support, alter Source/resource limits, or waive schema/other native checks. The separate row-split23/17 versus26/14 disposition is outside this story.

Use the retained anchor-eight, remaining24 and footer-and-row source-triage packets under `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh` as failed inputs and source facts, not a passed baseline. The normal design, claim, implementation, independent review and qualification lifecycle remains required. Coordinate exclusive Word layout source ownership with other S96.1 work. Registration creates no new plan, claim, status reset, peer-cap reset, completion credit or public API change.

### F-X289, Requalify historical native kerning and right-edge coverage

**Sprint**: S96.1
**Size**: L
**Depends on**: F-X273
**Test gate**: differential
**Spec reference**: 08-rendering-spec.md effective Word kerning and source nominal fonts, and 12-testing-strategy.md bounded release exceptions and native evidence.

Own the approved qualification debt for50historical native right-edge measurement instances, not50named files. Preserve any recovered per-instance source, text/owner occurrence, font profile and native/library artifact joins without claiming the approved fresh-source replacement reconstructs them. Do not invent historical ZIP/PDF custody or identify the current55recipes or five K1 threshold inputs as the original set without proof. Preserve original tests, historical failures, absent observations, fresh reported-case checks and the unchanged0.5pt metric.

Use the user-approved Q-S961-01 replacement: the45named fresh sources in the F-X289 design with their exact per-case applicability and unchanged metrics. Historical50-instance equivalence remains permanently unproved and disclosed. Record honest source/artifact identities, affected A1/A3/A4/A7/A8 consumer applicability and a different invariant discriminator before qualification. No arbitrary50-case campaign, new API, font substitution, source offset, kerning-policy change, tolerance relaxation or blanket native waiver is approved. Existing current failures and original public/operation checks remain separate gates. Use the sealed f273-original50-recovery-1 packet as custody analysis, not passed native equivalence. The normal lifecycle remains pending, with no provider-status, count, review-cap or completion reset.

The exact four retained TOC inputs require finite explicit rebuild support for their standalone heading-simple owners. Use the closed F-X289 contract: one adjacent direct main-body owner, positively proved bounded properties/ordinary cache and explicit heading-range instruction, empty complex-envelope conversion on an unpublished candidate and the existing TOC generation pipeline. Original complete scans remain first, unsupported shapes decline before added fallible helpers, and only full final success publishes. Unsupported or unproved simple shapes retain their old cache/diagnostic behavior. Keep the original inputs,2/2/3/2 entry criteria, real physical targets and all native/font/geometry qualification. This bounded repair changes no public signature, historical identity, dependency, story count or acceptance threshold.

The required entry-style append must not rewrite existing styles bytes. A qualified shared Native styles publication rule keeps the original part and inserts only the generated new style suffix when a strict append is proved, with the exact old full-writer result for every other state. It applies to every ordinary styles append, not only TOC, and adds no public API, flag or retained owner.

### F-X290, Repair measured legacy Word kerning and line-number edge differences

**Sprint**: S96.1
**Size**: L
**Depends on**: F-X273
**Test gate**: differential
**Spec reference**: 08-rendering-spec.md effective Word shaping and generated line numbers, and 12-testing-strategy.md bounded release exceptions and native evidence.

F-X290 is pending design and unclaimed in S96.1. It owns only the user-approved three measured legacy Word compatibility kerning/superscript cases and one measured line-number edge. The legacy cases are k1-threshold-1, k1-threshold-3 and k1-threshold-4 under the original mode12/default-compatibility profile, with maxima3.715936pt,3.715936pt and4.946208pt. The fourth case is label3bottom in native-line-style-enabled-explicit-defaults at0.511225pt against0.5pt. Preserve every failed outcome and the unchanged0.5pt metric. The single mode15direct-enabled control passes, but does not qualify all threshold/superscript variants. Historical50instance recovery remains separately owned by F-X289. No other current failure, source policy, native/runtime/release gate, provider status, completion count or review cap changes.

Restore affected native behavior or explicitly close its source-supported compatibility contract through the normal approved design before implementation. Preserve exact mode12/mode15 source distinctions, source nominal sizes and qualified physical glyph/metric identities. Include threshold inheritance/direct override, nominal superscript decision, generated-number tuple and a genuinely different invariant. Do not apply font/offset/spacing adjustments merely to fit the reference. Keep old failures and all input/producer/Word-version joins. No historical50instance equivalence, new API, source-model scope, tolerance relaxation or broad native waiver follows. Normal claim, implementation, independent review and fresh affected qualification remain pending, with no completion credit or cap reset. Under Q-F322-4 the saved-line label 3 lower-edge obligation of A4 (0.511225 pt against 0.5 pt) and the K1 11 pt first-line residual move to F-X322, which owns their repair and their Word 16.115 qualification. F-X290 no longer waits on them.

### F-X291, Preserve whole-word runs in word-granularity comparison

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X272, F-X279
**Test gate**: regression
**Spec reference**: 03-architecture.md comparison ownership and attributed text, 10-bindings-spec.md comparison granularity and revision projections, and 12-testing-strategy.md actual build and performance evidence.

Own Issue446 case1 on released Word0.17.0. Restore whole-word or compatible text-stretch output instead of one run or text element per character. Preserve the exact one-word replacement and200-paragraph reproductions, the400 revision records in the latter, accepted/rejected destinations, effective formatting, text and revision ownership, and supported run/character granularities. Existing equivalent split-run comparison and protected-owner refusal contracts stay intact. Coalescing must not cross fields, markers, drawings, opaque XML or incompatible attributed owners. Identify the actual fragment and serialization invariant before patching, and include a different discriminator with mixed formatting and a protected boundary.

Measure the reported compare/public-output boundary on identified baseline and repaired ordinary artifacts with input construction outside the clock. Preserve the reporter's0.65s/6.85s and245/517KiB observations as reported history, not current measurements or new absolute budgets. Record current elapsed time, complete XML bytes, run/text-element counts and exact semantic destinations. Keep all existing numerical performance criteria separate and unchanged. Registration creates no implementation, passed reproduction, source claim or closure. Issue446 can close only after all three case obligations and the separate F-X294 performance follow-up are qualified.

### F-X292, Move complete comment-thread anchors with their root

**Sprint**: S96.1
**Size**: L
**Depends on**: F-X279
**Test gate**: differential
**Spec reference**: 03-architecture.md comment graph and physical ownership, 04-opc-and-packaging.md source-preserving marker publication, 10-bindings-spec.md comment thread movement and live handles, and 12-testing-strategy.md native evidence.

Own Issue446 case2. Moving an existing root thread through move_comment_to_text, move_comment or the CLI comment move route must relocate every supported ranged descendant's range and reference coherently with the root. Removing the old text afterward must not silently discard replies whose thread moved. Preserve root/reply identities, author/text/initials, resolved and parent metadata, actual crossing-marker order, unrelated comments and exact source neighbors. Legacy rangeless replies remain supported under their existing graph policy. A reply passed as an independently movable root keeps its documented refusal. Do not infer a thread from numeric adjacency or re-create replies with new IDs as the repair.

Complete movement uses one prepared transitive graph and physical-anchor inventory, partitions each shared source run once and preserves all four accepted descendant cardinalities. Every ranged descendant receives the exact destination. Starts retain physical source order at the start boundary, while ends and references retain their interleaving at the terminal boundary. Imported old positions across these groups normalize to the destination. Markerless and point-only descendants gain no invented range or reference. Canonical coordinates remain authoritative while captured atoms retain original source and namespace facts. Complete closure validation prevents a root-equal destination from bypassing an incoherent descendant. Cover nested replies, same-story and supported cross-story destinations, held/fresh and save/reopen behavior, and unrelated overlapping threads. Unsupported or inconsistent selected graphs refuse atomically. Generic removal and revision-resolution boundaries stay intact. Final native Word open/save/reopen and SDK evidence must bind actual moved thread bytes alongside Native/Python/CLI agreement. Those observations remain explicit acceptance work, with no native result inferred from implementation or self round-trip.

### F-X293, Align grid-span and cell-merge empty-cell handling

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X277c
**Test gate**: regression
**Spec reference**: 03-architecture.md checked table ownership, 04-opc-and-packaging.md preserved cell XML and child order, 10-bindings-spec.md table grid edits and cell merge, and 12-testing-strategy.md physical-owner and atomicity controls.

Own Issue446 case3, the remaining Issue432 case4 follow-up. set_cell_grid_span must accept the exact consumed cell whose sole empty paragraph carries alignment/properties when Cell.merge accepts that same input. Preserve target text Total and the single surviving paragraph. Reconcile the actual semantic empty-cell classifier used by both routes instead of deleting paragraph properties or catching an error. Do not broaden empty classification to text, fields, drawings, note/comment markers, revisions, unsupported wrappers or opaque payloads without an explicit supported contract.

Cover the public Native and installed Python setters, saved/reopened XML, current grid and merge topology, nested/direct physical cell selection, held-owner invalidation and unchanged-on-refusal publication. Use different nonempty and source-preservation controls beside the properties-only positive. Keep bounds/error order and existing Cell.merge behavior. Use existing regression carriers, with schema order and SDK checks in the final affected union. No new API, source module, output baseline, completion credit or Issue446 closure follows from registration.

### F-X294, Repair default and sparse comparison throughput regression

**Sprint**: S96.1
**Size**: L
**Depends on**: F-X284, F-X291
**Test gate**: regression
**Spec reference**: 03-architecture.md comparison preparation and Source ownership, 10-bindings-spec.md public comparison consumers, and 12-testing-strategy.md bounded work and identified artifact measurements.

Own Issue446 comment6739409618. Preserve all four reported rows:400changed of400paragraphs and100changed of1000paragraphs, each at run and word granularity on ordinary macOS arm64 wheels. The reported run outputs keep the same XML size across0.16.4and0.17.0, so fixing per-character output in F-X291 cannot alone qualify this separate regression. Retain the exact public compare boundary, fresh source/edited setup, output semantics and explicit default-versus-run agreement. Original reporter times and sizes stay attributed history, not a universal latency budget or an observation at repaired source.

Use F-X284's authenticated ranking and actual F-X291 provider completion before implementation. Specify a bounded producer mechanism, genuine deterministic work sensitivity control and predeclared baseline/current timing method before claiming the story. Preserve newly required comparison/field/source/revision postconditions instead of bypassing validation to imitate an older implementation. Measure actual ordinary baseline and repaired artifacts with all setup outside the clock, retain unfavorable samples, and distinguish output assembly from shared preparation and default-run costs. Any remaining unexplained regression or unmet contract stays open, without favorable unchanged-artifact retries or invented absolute thresholds. Keep existing F-X285 original numerical protocols independent and unchanged. Issue446 case1 requires this story as well as F-X291. No implementation, timing pass, provider completion or issue closure follows from registration.

### S96.1 static performance review registration, 2026-11-09

The user asked on 2026-11-09 to register the recommendations of a static, read-only performance review of `3c3a89d6` as S96.1 backlog items. The review names each cost with its source location, a proposed mechanism and the invariants to keep. It ran nothing and measured nothing, so it is design input to F-X284, not a baseline, a bottleneck ranking or a timing claim. F-X295 through F-X308 below are pending, unclaimed and undesigned. Each depends on F-X284, whose authenticated ranking decides order, merges, splits or archival before any claim. None changes the F-X285 original numerical protocols, the F-X286 memory contract, the F-X291 or F-X294 ownership of Issue446, or any API, output, Source/resource or ownership contract. Output-neutral stories keep the hash harness unchanged. F-X306 and F-X307 are the only stories expected to move output, and each needs its own declared harness delta. Comparison mechanisms from the same review (memoized namespace parents, shared run sources, lazy run capture, Myers alignment with prefix and suffix trimming) are candidate inputs to F-X294 and F-X291, not a new story.

### F-X295, Gate per-call work budgets and scaling ratios in tracked tests

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X284
**Test gate**: tracked Native work-budget tests plus a tracked growth-ratio suite run against an ordinary release artifact.
**Spec reference**: 12-testing-strategy.md Styles and cell edit performance contract, 15-build-and-toolchain.md CI job matrix, and 03-architecture.md Shared styles and cell edits.

The Word and PowerPoint scaling catalogues and the Issue378, 389, 398, 403, 407, 437, 445 and 446 reproductions live under gitignored `.claude/scratch/`, so no ordinary pull request runs them and growth regressions have shipped in 0.16.0, 0.16.1 and 0.17.0. Promote the existing private staging counters (`note_staging_work` and the F-X268 counters) into always-available test counters for whole-document clones, full main-part serializations, full owner inventories, part re-parses and ZIP writes. Assert per-API budgets for named public calls, for example zero whole-document clones and zero full serializations for a cell paragraph setter. Track the growth-ratio scripts in an existing test location and run them in CI against a release build with generous small-versus-large ratios. Counters are the primary gate because they are deterministic. Timing ratios are secondary and never replace the F-X285 original protocols.

### F-X296, Linearize cell paragraph location and keyed package lookups

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X284
**Test gate**: regression plus F-X295 work budgets.
**Spec reference**: 03-architecture.md Shared Word document operations, and 04-opc-and-packaging.md The package and Checked Word operation source ownership.

`Document::cell_paragraph_story_location` clones the document, serializes the whole body and calls `modeled_main_cell_route` for each preceding cell owner, each of which scans the whole XML twice more, so a cell paragraph lookup costs cell position times document size. The linear `modeled_main_cell_routes` already serves a sibling route. Use it once, reuse serialized blocks, and drop the clone used only for identity. `Paragraph.add_run`, `add_hyperlink` and `add_equation` in a cell reach the same route, sometimes twice per call. `deterministic_part_key` scans every part name on every `get_part`, `contains_part`, `set_part` and `remove_part`. Add an exact-match fast path and an identity index after proving its tie-break unreachable for read packages. `Relationships::get_by_id` is linear and `allocate_id` is quadratic over repeated additions. Index them. Preserve every `ContentLocation`, owner index, fingerprint and error order, keeping the old routes as debug oracles.

### F-X297, Publish Word edits without save-twice proofs or re-parse change detection

**Sprint**: S96.1
**Size**: L
**Depends on**: F-X284, F-X295
**Test gate**: regression plus F-X295 work budgets.
**Spec reference**: 03-architecture.md Owned publication and causal paths, and 10-bindings-spec.md Python Word document operations.

`Document::saves_as` stages and saves both packages and rereads them to decide whether an edit changed anything. Four binding publishers use it, and `set_page_border` compares a candidate with itself to prove it saves. Each staging also re-parses settings, webSettings, comments, commentsExtended and custom properties to detect change, and parses every header and footer when the Hyperlink style is absent. Decide no-op from the edited delta plus per-part dirty state, prove savability by serializing only changed blocks and parts, and reuse the `StylesPartCache` style proof for the other related parts. Keep `WordPieces` across a non-committing `install_inner` instead of resetting them, after confirming the reset rationale. Preserve that byte-identical edits do not retire handles, that an unsavable candidate is refused before install, and that unchanged parts keep producer bytes.

### F-X298, Share Word models copy-on-write and splice the owner inventory

**Sprint**: S96.1
**Size**: XL
**Depends on**: F-X284, F-X295, F-X297
**Test gate**: regression plus F-X295 work budgets and F-X286 memory comparison.
**Spec reference**: 03-architecture.md Owned publication and causal paths and Shared Word document operations, and 10-bindings-spec.md Python Word document operations.

`clone_for_staging` deep-clones the body, numbering, footnotes, comments, commentsExtended, glossary, settings, theme, font table and identifier sets, and `Run.text` does it three times per call. The opening model, the staged block scans and the Python pieces each hold another model copy. Extend the proven `Arc<CT_Styles>` pattern to body blocks and those parts with `Arc::make_mut`, compare blocks by pointer before deep equality, and share one `Arc` across the opening model, block scans and pieces. Replace whole `prepare_word_revision` inventory and index rebuilds with a splice over the changed block range, and use the existing index lookup instead of a linear owner position. Keep `assert_word_pieces_rebuild` as the debug oracle. Expected to split into a model child and an inventory child before claim. Preserve candidate isolation, atomic refusal, held-handle semantics and unchanged bytes.

### F-X299, Share PowerPoint package metadata copy-on-write and bound structural commits

**Sprint**: S96.1
**Size**: L
**Depends on**: F-X284, F-X295
**Test gate**: regression plus F-X295 work budgets.
**Spec reference**: 03-architecture.md PowerPoint checked XML ownership, 04-opc-and-packaging.md Checked PowerPoint XML transactions, and 10-bindings-spec.md Live PowerPoint masters and layouts.

Part bytes are already shared, but a `Presentation` clone deep-copies part names, relationships, content-type overrides, the media store and themes, and a Python `add_picture` clones three times. Hold the package, media store and themes behind `Arc` with `Arc::make_mut`, and stage `ShapesMut::add_picture` onto the caller's candidate. Structural commits rerun staging, full graph validation, a media rescan and a field-identity scan of every XML part. Validate only changed graph entries and share the field identities. `replace_text` and `replace_all` serialize every slide and then save twice. Serialize only changed records. Cache next part ordinal and slide id for `add_slide`, address live owners by stable slide identity instead of ordinal, and return master references instead of cloning `CT_SlideMaster` per geometry query. Keep the existing debug whole-deck checks as oracles.

### F-X300, Reuse bundled fonts and index shaping and layout caches

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X284
**Test gate**: regression with the hash harness unchanged.
**Spec reference**: 15-build-and-toolchain.md Deterministic rendering, and 08-rendering-spec.md Performance and Native Office font consumption.

Every deterministic `FontManager`, including the Python PDF default, wasm, `measure_content` and per-slide timeline rendering, copies all 9.1 MB of bundled faces and has fontdb parse them again. Build the bundled database once per process and register static slices without copying, keeping database order and face identifiers. The shaping memo scans up to 2048 entries per lookup after allocating its key, and the paragraph cache scans up to 4096. Index both while keeping eviction order. `split_text_subsegment` counts characters from the start of the run for every word chunk, which is quadratic in run length. Carry a running offset. Skip ICU word segmentation when a segment holds no SA character. Replace the per-block XML serialization used as a restart cache identity with block identity. Every change must leave layout, PDF and raster bytes unchanged.

### F-X301, Share media and caller-font bytes through layout, export and output

**Sprint**: S96.1
**Size**: L
**Depends on**: F-X284
**Test gate**: regression with the hash harness unchanged, plus F-X286 memory comparison.
**Spec reference**: 08-rendering-spec.md The PDF backend and The rasteriser, 04-opc-and-packaging.md Presentation semantic export resources, and 10-bindings-spec.md Python API shape.

Image bytes are copied into the layout input, again into the retained engine context, again for revision layout, and once per placement, so a header logo on 200 pages becomes 200 copies. The registry re-sorts and rehashes every image per layout. Caller fonts are held five times and byte-compared twice per relayout. PDF, raster, HTML and PowerPoint Markdown/HTML export decode, hash or encode each occurrence again, and PowerPoint export uses a bitwise CRC and computes SHA-256 even for inline output. Share bytes by `Arc`, compare by pointer before bytes, cache the media registry in the engine, and memoize decode, hash and encoding results per media identity. `ImageData.data` and `PositionedElement::Image` are public, so their type change needs an explicit API decision before design approval. Media identifiers and output bytes stay unchanged.

### F-X302, Prefilter and single-pass text replacement

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X284
**Test gate**: regression plus F-X295 work budgets.
**Spec reference**: 03-architecture.md Shared Word document operations, and 10-bindings-spec.md Python Word document operations.

Placeholder replacement admits and clones every paragraph for every pattern even when the paragraph cannot match, and rebuilds the paragraph text and character map after every match. Batch replacement always flushes, copies each text-bearing part and re-parses the whole document when anything changed. Prefilter paragraphs by their text with one multi-pattern pass, collect all matches in one pass and apply them from the end, and stage only changed parts. Preserve match order, counts, formatting attribution, revision behavior and atomic refusal.

### F-X303, Reduce package open copies and XML capture allocations

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X284
**Test gate**: regression with the hash harness unchanged.
**Spec reference**: 04-opc-and-packaging.md The package and Producer read and writer authority.

Package open copies every part into its shared buffer while the raw map is still alive, doubling peak memory, and reads entries without reserving their declared size. Move each buffer instead of copying it. Raw XML capture converts every borrowed event into an owned event before writing into an unsized buffer. Write borrowed events and pre-size. Attribute helpers return an owned string for every attribute. Return borrowed text where no unescaping is needed. Drop or rebuild `serialization_proof` lazily once block bytes prove the main part. Unchanged parts keep exact bytes and validation order.

### F-X304, Release the GIL for open, save and structural edits

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X284
**Test gate**: regression with a threaded binding control.
**Spec reference**: 10-bindings-spec.md The PyO3 lifetime problem and Python API shape.

rpptx-py holds the GIL through open, `from_bytes`, save and `to_bytes`, and rdocx-py holds it through open, while rdocx-py already releases it for save and rendering. Detach around those calls and long structural edits. Document that a concurrent mutable borrow from another thread raises instead of blocking. Preserve error types, error order and callback invocation.

### F-X305, Render and export pages in parallel behind a feature

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X284
**Test gate**: regression with the hash harness unchanged and the feature on and off.
**Spec reference**: 08-rendering-spec.md The PDF backend and The rasteriser, and 15-build-and-toolchain.md Feature flags.

Nothing in the workspace renders in parallel. PDF content streams and deflate, per-font subsetting, image decode, raster pages and PowerPoint slides are independent once layout is complete. Add a `parallel` feature, off for wasm32, whose named consumers are the CLIs and Python wheels, and collect results in order so output is byte-identical with the feature on or off. Layout and pagination stay sequential.

### F-X306, Dedup PDF images and renumber fonts for a reusable deterministic engine

**Sprint**: S96.1
**Size**: L
**Depends on**: F-X284, F-X300
**Test gate**: regression with a declared and reviewed hash-harness delta.
**Spec reference**: 08-rendering-spec.md The PDF backend, 15-build-and-toolchain.md Deterministic rendering, and 12-testing-strategy.md The hash harness.

Deterministic layout builds a fresh engine per call because PDF font resource names come from font identifiers that would otherwise depend on edit history, so the shaping and paragraph caches never serve the Python default. Renumber fonts densely in layout order at PDF emission, then retain one deterministic engine per document. The PDF writer also emits one image object per occurrence and inflates and re-deflates PNG data. Emit one object per media identity, and pass PNG and JPEG data through where their encoding allows. Both change PDF bytes, so record one reviewed baseline delta and keep it separate from neutral stories.

### F-X307, Store compressed media and raw-copy unchanged ZIP entries

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X284
**Test gate**: regression with a declared and reviewed hash-harness delta.
**Spec reference**: 04-opc-and-packaging.md ZIP identity and container metadata, and 12-testing-strategy.md The hash harness.

Save recompresses every entry at the default level, including JPEG, PNG and video that do not compress further. Keep each read entry's compressed bytes and checksum and copy unchanged entries raw, and store already-compressed media types without deflate. This changes output archive bytes, so the delta is declared and reviewed, and part contents stay byte-identical.

### F-X308, Reduce binary size and tune build profiles

**Sprint**: S96.1
**Size**: L
**Depends on**: F-X284
**Test gate**: artifact size receipts plus regression with the hash harness unchanged.
**Spec reference**: 15-build-and-toolchain.md Feature flags, Packaging, Dependency policy, and Embedded font inputs and consumer recipes.

All 32 bundled faces are embedded uncompressed in every CLI, wheel and wasm module. Store them compressed and inflate lazily per face. `rdocx` has no rendering feature, so wasm links layout, PDF, HTML, `scraper` and `regex`, and `rpptx` ties `scraper` to its default template. Add features whose named consumers are the wasm crates. Link ICU word segmentation without the CJ dictionary after Thai, Lao, Khmer and Myanmar fixtures prove identical boundaries. Add a CLI profile with `panic = "abort"`, a size-oriented wasm profile measured against render speed, `mimalloc` for the musl CLIs as their named consumer, and one `miniz_oxide` version. Consider profile-guided optimization only after the algorithmic stories land.

### F-X309, Preserve UTF-8 BOM story-part parsing and physical offsets

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X284
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md checked Word source ownership and preserved XML, 10-bindings-spec.md Python document opening and story consumers, and 12-testing-strategy.md Word document-operation parity controls.

[Issue447](https://github.com/tensorbee/rdocx/issues/447) reports that a leading UTF-8 BOM in word/header1.xml makes Document.from_bytes and Document.open fail with story item scan failed. The captured body SHA256 is60c4573bf2dd0fc68e3e2766af1a0fb65a763597ea7d1ec5968fda8fba80e1b4. The exact five-part public reproduction and reported version/platform claims are retained under `.claude/scratch/S96.1-github-intake-20261109-4`. They are reporter observations, not current local execution.

XML1.0 Fifth Edition [section4.3.3](https://www.w3.org/TR/xml/#charencoding) permits a leading UTF-8 encoding signature and excludes it from markup and character data. Repair the actual scanner/offset boundary without stripping every package part or changing source authority. Inventory affected header/footer/note/comment consumers before design, preserve already accepted main/rels/content-type routes and distinguish a leading signature from meaningful interior U+FEFF text. Do not claim the reporter's suspected other-part failures without source and execution proof.

Keep the unreduced Python open/from_bytes and Markdown reproduction, Native and CLI applicability, with/without declaration and BOM, qualified/non-ASCII/opaque payload and a different affected-story discriminator. Preserve exact untouched part bytes, physical owner/range fingerprints, source-relative slicing and save/reopen. Invalid XML still refuses under existing checks. Do not mask parse errors, add reader/resource allowances or normalize opaque source to gain admission. Use existing carriers, actual predecessor RED/fixed GREEN and independent review, followed by affected integrated schema/consumer/hash riders. No new API, file/module, fallback exemption or encoding expansion is selected by registration.

The approved repair uses one private exact-input0or3 displacement in the existing Native story, comment and revision seams. Whole-source positions and downstream physical owner comparisons share that domain. Actual-tag fragments and namespace-insertion maps translate only once. The real public nested-header edit uses a TableCell paragraph owner, separately from Native nested-control interval proof. Existing malformed, Source, resource, staged-publication and held-handle policies remain unchanged. Local functional evidence and final integrated schema, archive, binding/typing, WASM and hash acceptance remain separate. This correctness scope changes no original S96.1 performance protocol, F-X295 through F-X308 disposition or provider completion credit.

### F-X310, Refuse unsavable characters in body paragraph text and run appends before publication

**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md XML character admission and early free-text refusal, 10-bindings-spec.md Python paragraph text, 10-bindings-spec.md story links paragraph.

Assigning body `Paragraph.text` a string that holds a character XML 1.0 cannot carry, such as U+0001, currently succeeds. The revision advances, the held paragraph reads the new text, and only the next save fails. HLD 04 requires fallible free-text entry points to refuse earlier with the one-based character position. `add_paragraph`, `insert_paragraph`, `Cell.text`, cell paragraphs and Related story paragraphs already refuse atomically. The defect was found read-only during the F-X286 investigation and is identical in every memory policy.

Refuse such text on the body Paragraph.text route before any candidate edit or revision, with the existing add_paragraph character message. Q-S961-INT-07 widened the story to body `Paragraph.add_run` and external `Paragraph.add_hyperlink`, which refuse after their existing pre-publication refusals and before publication, with the labels `run text` and `hyperlink text`, leaving routes that already refuse unchanged. Valid text keeps its bytes. Check characters only, without widening to namespace or other source admission. Use an existing carrier with actual predecessor RED and fixed GREEN, and land it as its own labelled behavior commit. The hash harness is expected unchanged. No new API, file, module or flag is selected by registration.

### F-X311, Refuse unsavable characters in hyperlink relationship targets

**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md XML character admission and early free-text refusal, and relationship parts, 10-bindings-spec.md Python story links, 04-opc-and-packaging.md Word facade external hyperlink relationships, 10-bindings-spec.md Native story-scoped relationship operations.

An external hyperlink URL that holds a character XML 1.0 cannot carry, such as U+0001, is accepted by `Paragraph.add_hyperlink(text, url)` on a body paragraph. The call returns a run, and the next save fails in `/word/_rels/document.xml.rels`. The relationship target admission that `add_hyperlink_relationship`, `add_hyperlink_relationship_to_story`, `add_hyperlink_to_story` and `set_hyperlink_url` share has no character check. The defect was found by the F-X310 route inventory. The Cell and Related routes and the other writers are not yet observed.

Inventory every Python and Native writer of an external hyperlink target on every route, then refuse such a target before any change, naming the one-based character position, wherever it is accepted today and fails at save. Routes that already refuse keep their class and message. The Native `add_hyperlink_relationship` returns a plain String, so the design must decide the Rust API shape, such as an additive checked variant, with a semver statement. Use existing carriers with actual predecessor RED and fixed GREEN, independent review and its own labelled commit. The hash harness is expected unchanged. No new file or module is selected by registration. Under Q-S961-INT-09 and Q-S961-INT-10 the approved shape adds `Document::try_add_hyperlink_relationship` and `Document::try_append_hyperlink`, the latter checking text before URL, without changing the infallible writers, and checks the Python body route URL after its text refusal. Carriable whitespace in URLs is F-X312.

### F-X312, Preserve tab, line feed and carriage return in hyperlink relationship targets

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X311
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md relationship parts and attribute value preservation, 10-bindings-spec.md Python story links.

A hyperlink URL that holds a tab, line feed or carriage return is legal XML 1.0 but is not preserved. Through Python `Paragraph.add_hyperlink` on a body paragraph the stored target reads back with a space. On a story route the call fails with "authored hyperlink relationship was lost". The defect was found by the F-X311 design inventory on 2026-11-12.

Inventory every writer and reader of an external hyperlink target, determine where the characters are normalized (attribute value normalization on read, or missing character references on write), and make each route either round-trip the exact target or refuse it consistently before any change. Routes that already behave correctly keep their behaviour. Use existing carriers with actual predecessor RED and fixed GREEN, independent review and its own labelled commit. Any hash delta must be declared. No new public API, file or module is selected by registration. Under Q-S961-INT-13 and Q-S961-INT-14 the approved contract round-trips the exact target on every route. `oxml_opc::relationship::Relationships::to_xml` writes tab, line feed and carriage return as character references, readers keep XML attribute value normalization, and no route gains a refusal.

### F-X313, Return an error instead of panicking when Python hyperlink appends exhaust relationship ids

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X311
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md relationship id allocation, 10-bindings-spec.md Python story links and error mapping, 04-opc-and-packaging.md Word relationship and numbering identifiers, 10-bindings-spec.md HTML and Markdown import.

Python `Paragraph.add_hyperlink` on a body or cell paragraph raises PanicException when the opened document's main relationships already hold `rId4294967295`. The bytes stay unchanged, but a panic is the wrong error. `Document.add_hyperlink_to_story` raises RdocxError in the same case. The defect was found by the F-X311 design probe on 2026-11-12.

Inventory every Python writer that reaches an infallible relationship writer, including the picture and image facades, and return the admission error through the existing error mapping instead of panicking, before any change. Keep the existing refusal order, including the tooltip and nesting refusals and the F-X310 and F-X311 character checks. Use the non-panicking helpers F-X311 adds where they apply. Under Q-S961-INT-16 this includes the Python `Document.from_markdown` and `open_markdown` template routes for links, images and lists, and `Document.insert_html` lists, which reach `html.rs` infallible writers, with crate-private non-panicking helpers and no new public API. The helpers are `stage_hyperlink_relationship`, `stage_embedded_image` and `stage_list_definition`, and F-X315 reuses `stage_embedded_image`. Use existing carriers with actual predecessor RED and fixed GREEN, independent review and its own labelled commit. The hash harness is expected unchanged. No new public API, file or module is selected by registration.

### F-X314, Preserve tab, line feed and carriage return in Word part attribute values

**Sprint**: S96.1
**Size**: L
**Depends on**: F-X312
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md preserved XML and attribute values, 10-bindings-spec.md Python story links.

A Word part attribute value such as `w:tooltip` that holds a tab, line feed or carriage return is written literally, and XML 1.0 attribute value normalization reads it back as a space. The F-X312 design probe saw this on 2026-11-12. The user routed it under Q-S961-INT-15.

Inventory the Word part attribute writers that can receive these characters from public input, write them as character references so the exact value round-trips, and keep every other byte unchanged. Under Q-S961-INT-22 the story also repairs the raw-byte attribute readers for font names, style names and ids, style references and font table names, which today read `R&D` back as `R&amp;D` and write `R&amp;amp;D`, and then applies the same rule to them. Under Q-S961-INT-23 it also covers custom document property names in `docProps/custom.xml`, written by the shared oxml-core crate, and the preserved attribute writers that lose character references when an opened element is regenerated. Use existing carriers with actual predecessor RED and fixed GREEN, independent review and its own labelled commit. Any hash delta must be declared. No new public API, file or module is selected by registration. Under Q-S961-INT-24 the story also decodes the theme `a:latin/@typeface` read of the legacy public `Theme::from_xml`, which has no production caller, so it agrees with the production `oxml-drawing` path. Under Q-S961-INT-25 decoding makes existing refusals reachable from opened documents, the ODT font family and non-XML character refusals, the save refusal for a non-XML character and the EPUB style identifier refusal, and the user accepted them as consistency with fresh documents. The approved contract writes attribute values with decimal references for tab, line feed and carriage return, makes the raw-byte readers decode with XML attribute value normalization while keeping the raw text of a value that cannot be decoded, and adds no authoring or open refusal. The `oxml-core` custom property change carries the `rpptx` family release obligation recorded in the plan.

### F-X315, Return an error instead of panicking when rich mail merge exhausts template relationship ids

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X313
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md relationship id allocation, 10-bindings-spec.md Native mail merge.

Native `mail_merge_rich` and `mail_merge_sections_rich` return Result but, by source, can panic through `embed_image` (crates/rdocx/src/field.rs 8139) when the template's relationship ids are exhausted. Python cannot reach them. The F-X313 design found this on 2026-11-12. The user routed it under Q-S961-INT-19.

Reproduce the panic, then return the admission error through the existing Result using the non-panicking image helper F-X313 adds, before any change. Use existing carriers with actual predecessor RED and fixed GREEN, independent review and its own labelled commit. The hash harness is expected unchanged. No new public API, file or module is selected by registration.

### F-X316, Keep each record's images and fragment parts in rich section mail merge

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X315
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md relationship ids and media parts, 10-bindings-spec.md Native mail merge.

Native `mail_merge_sections_rich` stages each record into its own clone of the template and keeps only the first record's package, copying later bodies without their relationships or parts. Reproduced on 2026-11-12: four records with four different images save four sections that all show the first image, and a text-first record leaves later sections referencing a missing relationship, so the package is corrupt. `mail_merge_rich` per record is correct. The reproduction is retained in the temp custody folder under s961-candidate-bugs-1.

Make every record's images, fragment parts and relationships survive in the combined document with distinct relationship ids and media names, keeping template-held parts shared and identity remapping for bookmarks and controls. Use existing carriers, including the F-X265 rich merge picture helpers, with actual predecessor RED and fixed GREEN, independent review and its own labelled commit. The hash harness is expected unchanged. No new public API, file or module is selected by registration.

### F-X317, Preserve tab, line feed and carriage return in PowerPoint theme names

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X312, F-X314
**Test gate**: regression
**Spec reference**: 06-presentationml-model.md theme part, 04-opc-and-packaging.md attribute value preservation.

`Presentation::set_theme_name` and the Python `Theme.name` setter write tab, line feed and carriage return literally into the theme root `name` attribute, so every reread returns a single space. Reproduced on 2026-11-12 on both the replace and insert paths. Non-XML characters are already refused. Round-trip these characters as decimal character references, as F-X312 does for relationship targets, keeping every other byte unchanged. Use existing carriers with actual predecessor RED and fixed GREEN, independent review and its own labelled commit. The hash harness is expected unchanged. No new public API, file or module is selected by registration. Under Q-S961-INT-13 the approved contract writes tab, line feed and carriage return in the theme root `name` as decimal character references on the replace and insert paths and through the Python `Theme.name` setter. It reuses the single private `escape_attribute_value` that F-X314 adds to `crates/rpptx/src/lib.rs`, so F-X317 depends on F-X314 and is claimed after it integrates. The non-XML character refusal stays, and its reported line and column follow the written references.


### F-X318, Give rich mail merge header and footer copies fresh identities and keep imported bookmark ids distinct

**Sprint**: S96.1
**Size**: L
**Depends on**: F-X316, F-X319
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md rich mail merge, 04-opc-and-packaging.md fragment part import.

When a rich mail merge imports a fragment that carries a section break, its header and footer parts are copied, but the importer builds its bookmark identity map from the body, notes and comments only, so a REF field or anchor in a copied header or footer keeps the fragment's original bookmark name. It dangles in `mail_merge_rich` and `mail_merge_sections_rich` alike, and in sections mode a later record's header can resolve to the first record's bookmark. Found by the F-X316 microscope on 2026-11-13 (probes P7 and P8). Rename header and footer references with the same identity map as the body, and make the F-X316 section remap follow header and footer copies of later records. Use existing carriers with actual predecessor RED and fixed GREEN, independent review and its own labelled commit. The hash harness is expected unchanged. No new public API, file or module is selected by registration. Under the INT decision of 2026-11-13 it also assigns fresh identities to copied header and footer content, so a fragment whose header defines a bookmark no longer makes `mail_merge_sections_rich` refuse with a duplicate bookmark id, and copied headers no longer repeat drawing ids. Under the INT decision of 2026-11-13 it also keeps bookmark ids defined in imported notes and comments distinct from body bookmarks, so a fragment whose footnote or comment defines a bookmark no longer refuses with a duplicate bookmark id in either rich merge method, or repeats a bookmark id through `import_fragment`.

### F-X319, Keep region row fragment note and comment references in rich mail merge

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X316
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md rich mail merge.

The region row path of rich mail merge renames a fragment's bookmarks a second time after import (`field.rs` near the region row fragment remap), while the fragment's note and comment copies keep the names the import gave them, so their REF fields and anchors can point at bookmarks that no longer exist. Found by source reading during the F-X316 microscope on 2026-11-13. Apply the remap to the record's companions, as F-X316 does for sections, or rename once. Use existing carriers with actual predecessor RED and fixed GREEN, independent review and its own labelled commit. The hash harness is expected unchanged. No new public API, file or module is selected by registration.

### F-X320, Write story editor items without redundant namespace declarations

**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md story source publication.

The Native story editor route, `edit_story_paragraph`, saves an edited cell paragraph that keeps redundant `xmlns:mc`, `xmlns:r`, `xmlns:w` and `xmlns:wp` declarations, 1180 bytes against the writer's 878 for an equal model. The output is valid. This is the F-X286 retained P1 302-byte difference, registered under Q-S961-INT-32 for S97. Any repair changes shipping output and needs a declared hash delta. Moved from S97 into S96.1 by the user under Q-S961-INT-39 on 2026-11-13, so F-X286 can retire its retained P1 exception.

### F-X321, Move the stable family to 0.18.0 and the incubating family to 0.16.0

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X298, F-X301
**Test gate**: regression
**Spec reference**: 15-build-and-toolchain.md version carriers and release preflights.

F-X298 changes the public body content vector and F-X301 changes the public image and caller font byte fields, both deliberate Rust source breaks. Under Q-S961-INT-33 the stable family moves from 0.17.0 to 0.18.0 and the incubating family from 0.15.0 to 0.16.0 in every version carrier, with the release family preflights and pinned CI assertions in `scripts/test_sprint_workflow.py` updated, so the final strict SemVer union passes. No product behaviour changes.

### F-X322, Close the Word body baseline residuals at 11 and 24 pt

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X290
**Test gate**: differential
**Spec reference**: 08-rendering-spec.md Word body metrics.

Withdrawing the F-X290 body baseline rule under Q-S961-INT-31 reopened the 11 pt first line residual and the 0.511 pt saved line gap that F-X290 A4 was meant to close. Under Q-S961-INT-35 they are fixed in S96.1 with new Word 16.115 measurements at several sizes, under the Q-S961-INT-34 pin. Any rule must stay within tolerance of the Word 16 Calibri 48 pt measurement in `word_line_height_regressions::a_first_line_puts_its_baseline_where_word_draws_it`, use no fitted constant, and declare any hash delta exactly. Under Q-F322-4 F-X322 owns the saved-line label 3 obligation of F-X290 A4 and the K1 11 pt first-line residual, with the unchanged 0.5 pt label bound and the Word 16.115 pin of Q-S961-INT-34.

### F-X323, Return the current layout after an owned text replacement

**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression
**Spec reference**: 03-architecture.md layout caches and staged publication.

`Document::try_replace_all_expected_owned` runs the replacement on the consumed document and returns it through `finish_staged_candidate` without clearing its completed `layout_cache` and `deterministic_layout_cache`, so `layout_deterministic` returns the pre-replacement layout after a successful replacement. Public `replace_all` stages through `clone_for_staging`, which drops the caches, and is correct. Confirmed on 2026-11-13 and routed to S96.1 under Q-S961-INT-37. Invalidate exactly the caches the replacement makes stale, with actual predecessor RED and fixed GREEN, independent review and its own labelled commit. The hash harness is expected unchanged.

### F-X324, Escape story text and part names in CLI Markdown conversion

**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md CLI conversion, rdocx-html Markdown escaping.

`push_markdown_stories` in `crates/rdocx-cli/src/commands.rs` (from F-X143 and F-X203) appends header, footer, note and text box text and the part name to converted Markdown without escaping, while the `rdocx-html` body writer escapes Markdown inline characters and block-start markers and the HTML sibling `push_html_stories` escapes its text. A document can therefore place raw Markdown or inline HTML into converted output, which a renderer that allows HTML could execute. Found by an automated security review on 2026-11-13 and moved into S96.1 by the user under Q-S961-INT-38. Reuse the body writer's escaping for story text and part names, without a second escaper, with actual predecessor RED and fixed GREEN, independent review and its own labelled commit. The hash harness is expected unchanged unless a sample story carries an escapable character, in which case the delta is declared exactly.

### F-X325, Keep rpptx-cli lint-clean without the default template feature

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X308
**Test gate**: regression
**Spec reference**: 15-build-and-toolchain.md feature profiles.

`cargo clippy -p rpptx-cli -- -D warnings` with normal features fails on two dead-code lints in `crates/rpptx/src/lib.rs`, `add_unstyled_shape` and `unstyled_preset_member`, which are unused once `default-template` is off. It fails the same way before S96.1, and the all-features workspace clippy in the final gate does not reach it. Found by the F-X301 remediation on 2026-11-13 and moved into S96.1 by the user under Q-S961-INT-38. Gate the two helpers to the features whose code calls them, or otherwise make every supported rpptx-cli feature profile lint-clean, and add that profile to the gate so it cannot regress. Keep every feature profile's public surface unchanged. The hash harness is expected unchanged.

### F-X326, Remove the temporary directories the issue435 tests create

**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression
**Spec reference**: 12-testing-strategy.md test hygiene.

The `issue435` tests in `crates/rpptx/tests/integration.rs` create `rpptx-issue435-*` temporary directories through `issue435_temp_directory` and leave about 60 behind on every passing run of the integration binary. Found by the ten-slide investigation on 2026-11-13 and moved into S96.1 by the user under Q-S961-INT-38. Remove each directory when its test ends, pass or fail, with a control showing a full run leaves none, independent review and its own labelled commit. No product source changes. The hash harness is expected unchanged.

### F-X327, Evaluate fields in even headers and footers while even and odd headers are off

**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md header and footer references, 10-bindings-spec.md field evaluation.

Design contract pass 3 of F-X318 saw `evaluate_fields` refuse a synthetic document whose first-page header part is retyped as `w:type="even"`, on the unmerged source as well, so it predates F-X318 and F-X319. Moved into S96.1 by the user under Q-S961-INT-38. First establish with an authored even header, and a document Word saves with odd and even headers, whether rdocx refuses input Word accepts. If it does, make `evaluate_fields` accept it with actual predecessor RED and fixed GREEN. If only the synthetic shape refuses and Word would not write it, record that finding with evidence and close the story without a product change. Independent review and its own labelled commit either way. The hash harness is expected unchanged. Outcome (a): python-docx 1.2.0 writes an even reference with the setting off by default, and the fix evaluates such a part without a physical owner.

### F-X328, Compile the rpptx integration tests with only the default template feature

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X308
**Test gate**: regression
**Spec reference**: 12-testing-strategy.md feature profile tests, 15-build-and-toolchain.md feature profiles.

The rpptx integration test binary built with only the `default-template` feature calls render-only code and fails to compile, with about 230 errors recorded at the F-X308 Base (`1d0cd644`), so that profile has no runnable integration suite. It predates F-X308. Found during the F-X308 integration on 2026-11-13 and moved into S96.1 by the user under Q-S961-INT-39. Gate the render-only test code to the features it needs, so `cargo test -p rpptx --no-default-features --features default-template --test integration` compiles and passes, and add that profile to the gate. Test-only, with no product source change. Independent review and its own labelled commit. The hash harness is expected unchanged.

### F-X329, Give template range copies their own header pictures and references

**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md template ranges, 04-opc-and-packaging.md header and footer references.

The F-X318 probes (P14) showed two template `{% for %}` range behaviours. A range whose section break references a header that holds a picture refuses with `invalid template: expanded owner has no prepared source provenance`. With a text-only header, both copies share one header part, so its `REF Loop` dangles, and the saved main part holds two `w:name="MailMerge1"` values. Logged on 2026-11-13 and moved into S96.1 by the user under Q-S961-INT-39. First establish what Word does with the same template expansion, then give each range copy correct header identities and references, consistent with F-X318's header and footer copy rules. Actual predecessor RED and fixed GREEN, independent review and its own labelled commit. The hash harness is expected unchanged.

### F-X330, Keep document text literal in Markdown conversion

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X324
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md Markdown conversion.

The shared `rdocx-html` Markdown body writer, also used by Python and WASM `to_markdown`, misrepresents some document text. A lone carriage return in `w:t` text passes `escape_block_starts`, which splits on line feeds only, so `safe\r# heading\r- item` renders as a heading and a list. A pipe row followed by a delimiter row such as `|-|-|` or `:-|-:` renders as a table. No HTML is injected, but the output no longer shows the document's text. Found by the F-X324 design contract pass 1 on 2026-11-13 with the pinned pulldown-cmark 0.13.6, and moved into S96.1 by the user under Q-S961-INT-40. Escape both in the shared writer, so body text and, through the F-X324 helper, story text are fixed together. Widened on 2026-11-13 by design contract passes 1 and 2: under Q-F330-3, a line that opens a block, the start of a paragraph, a line after a blank one or whitespace before a hyperlink, with four columns of leading whitespace is an indented code block, so its first whitespace character is written as `&#32;` or `&#9;`, and under Q-F330-4, an entity or numeric character reference in document text, part names and link destinations included, is written with its `&` escaped, so it shows as written. Actual predecessor RED and fixed GREEN, independent review and its own labelled commit. Any hash harness delta is declared exactly.

### F-X331, Keep references from outside a template range resolving to its repeated bookmarks

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X329
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md template ranges.

When a template `{% for %}` range repeats content that defines a bookmark, every copy receives a renamed bookmark, so a REF field, hyperlink anchor or other reference outside the range that names the original bookmark no longer resolves. This predates F-X329. Found by the F-X329 design contract pass 1 on 2026-11-13 and moved into S96.1 by the user under Q-S961-INT-41. Design a product rule, for example resolving the outside reference to the first copy or keeping the original name on one copy, checked against Word in the Word 16.115 session if needed. Sequenced after F-X329, which changes the range copies. Actual predecessor RED and fixed GREEN, independent review and its own labelled commit. The hash harness is expected unchanged.

Under Q-S961-INT-75 to Q-S961-INT-77, independent microscope pass1 confirms three in-contract reference-slot failures. Honor escaped quotes/backslashes and Unicode whitespace already admitted by the field lexer, detect an external HYPERLINK positional target after options, and replace the real first operand without substring-searching the field keyword. Retain actual24wrong-output observations and4positive controls across versioned, legacy, formatter and rich merge. The REF keyword collision predates F-X331, while NOTEREF newly reaches that shared patcher. Repair both under the same slot-only invariant, preserve non-template name-retention decisions and accepted limits, and require discriminating assertions plus a clean repeated independent microscope before completion. No additional public API, budget widening or baseline write.

### F-X332, Make the CI gate fail when any required CI job fails

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X325
**Test gate**: regression
**Spec reference**: 12-testing-strategy.md what CI runs, 15-build-and-toolchain.md CI.

The repository ruleset requires only the `CI gate` status, and the `ci-gate` job in `.github/workflows/ci.yml` reads the results of the clippy, fmt, doc, no-default-features, release-regressions and package-oxml-layout jobs only in owner mode, so a pull request whose clippy or fmt job fails can still show a passing gate. `/verify` enforces those checks locally. Found by the F-X325 microscope pass 2 on 2026-11-13 and moved into S96.1 by the user under Q-S961-INT-42. Make `ci-gate` require every job the gate is meant to cover in every mode, with a structural policy assertion in `scripts/test_sprint_workflow.py` and named mutations, and land it before the final hosted CI push of Q-S961-INT-36. CI and policy only, with no product source change. Independent review and its own labelled commit. The hash harness is expected unchanged.

### F-X333, Credit template range header copies in the scoped Field work ledger

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X329, F-X353
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md template ranges, 04-opc-and-packaging.md scoped publication.

F-X329 gives each template range copy its own header and footer parts. A copied header or footer paragraph that holds a scalar such as `{{ title }}` beside a field, renamed or not, such as a REF the copy renames or an unrenamed PAGE field, still refuses atomically with "normalized result exceeds its preflight source work", because the scoped operation's Field work ledger (`WordOperationWork::reserve_source_publication_copy`, `rdocx-oxml` text.rs) credits only the template header's own Field interval and gives a copy none. Notes avoid this because their paragraphs are frozen at ingress. Found by the F-X329 design contract passes on 2026-11-13 and moved into S96.1 by the user under Q-S961-INT-43. Add a bounded credit for header and footer parts copied by template range expansion: each copied Field interval is credited from its origin's admitted interval once per published copy, plus any rename delta, through a crate-public `ScopedWordOperation` call the importer makes under `for_template_repeat`. A Field that does not derive from an admitted origin still refuses, and total credit stays bounded by the origin's Field bytes times the copies published. rdocx-oxml tests cover one and several copies, a lengthening and a shortening rename, an unadmitted Field and the sticky refusal. In rdocx the F-X329 A12 cases, X8 with a renamed REF and X8c with an unrenamed PAGE field, render on the versioned, legacy, formatter and loop-only routes, and the interim F-X329 refusal "a copied header or footer paragraph holds a scalar beside a field" is removed under Q-S961-INT-45. Depends on F-X329, sequenced with F-X331. Independent review and its own labelled commit. The hash harness is expected unchanged.


The scoped credit provider and its XML-event and quoted-switch closure are owned by F-X353, which lands before this story. F-X333 consumes that reviewed provider in the Native template importer and retains every original copied-header/footer acceptance row and consumer. No allowance increase, supported-input reduction or final acceptance waiver follows from the split.

### F-X334, Write field results without a redundant run-level w namespace

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X320
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md story source publication, 10-bindings-spec.md field update.

The field result publishers that close a regenerated run or paragraph with `xml_fragment_with_namespaces` (`rdocx` field.rs and bibliography.rs, 14 call sites across dynamic content controls, simple heading and TOC edits, generated field results and `update_bibliography_caches`) can write `xmlns:w` on a run or paragraph whose parent already binds `w`. The XML stays valid and its meaning is unchanged, but the bytes carry a redundant declaration that Word never writes. Found by the F-X320 design contract passes on 2026-11-13 and moved into S96.1 by the user under Q-S961-INT-44. F-X320 excludes these publishers because their bytes sit under the field update, TOC and bibliography contracts and Word-captured run comparisons. Declare only the bindings the splice target's ancestors do not already hold, re-pin every affected field update, TOC and bibliography expectation with predecessor and fixed evidence, and keep the result namespace-correct for a fragment spliced into a part whose root lacks `w`. Independent review and its own labelled commit. Any hash harness delta must be declared in the plan.

Q-S961-INT-88 records the existing merge rule's retained empty-property case. A self-closing pPr or nested rPr can supply its own Word w binding when reopened for generated children. Read the scope inside that actual reopened retained tag, not the outside full.start scope. Six public related-header controls show3/4redundant generated declarations for the self-closing own-w cases and0for their opened/no-own controls on the provisional F334 product. Preserve the existing namespace/preservation contract and original50pins, add asserted cases and a precise empty-only mutant, then independent review. This is an in-scope clarification, not a duplicate feature or final acceptance.

### F-X335, Keep bold and italic markers next to punctuation working in Markdown conversion

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X330
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md Markdown conversion.

Word Markdown conversion writes a bold or italic run as `**text**` or `*text*` judging the delimiters at a field, content control or tracked change boundary as if they stood at the edge of the text, so emphasis next to punctuation or an adjacent unformatted word can render its markers literally, for example a bold `&` followed directly by plain text written as `**&**b`. Found outside the F-X330 diff by its microscope pass 2 on 2026-11-13 and moved into S96.1 by the user under Q-S961-INT-46. Make `render_inline` in `rdocx-html` emit emphasis that CommonMark reads as emphasis for every left and right neighbour class, or fall back to a form that does, with a validator leg against pinned pulldown-cmark and cmark-gfm. Independent review and its own labelled commit. The hash harness is expected unchanged unless a sample holds an affected run, which the plan must then declare. Widened on 2026-11-14 by the design: under Q-F335-1, a span whose `*` delimiters cannot flank is written with `_` before falling back to HTML, so emphasis across owner boundaries still imports as emphasis.

### F-X336, Render a scalar beside a field in a header or footer template range

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X333
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md template ranges, 04-opc-and-packaging.md scoped publication.

A template `{% for %}` range whose owner is a header or footer part refuses when a paragraph in it holds a scalar such as `{{ title }}` beside a field, even when nothing is copied to another part. The refusal comes from the same scoped Field work ledger that F-X333 credits for copied header and footer parts. Found by the F-X333 design contract pass 1 on 2026-11-14 and moved into S96.1 by the user under Q-S961-INT-47. Make the case render on the versioned, legacy, formatter and loop-only routes with a credit bounded in the same terms as F-X333, keep an underived Field refusing with a named template error, and pin header, footer, first-page and even-page owners. Independent review and its own labelled commit. The hash harness is expected unchanged.

### F-X337, Keep adjacent code runs as separate code spans in Markdown conversion

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X335
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md Markdown conversion.

Word Markdown conversion writes two adjacent code runs as `` `c``c` ``, which CommonMark reads as one code span holding literal backticks. An empty code-styled run is also written as a literal two-backtick span, as the F-X335 design contract pass 3 found on 2026-11-14. The F-X337 design draft also found that a code run drops a line break, carriage return or no-break hyphen inside it, and that a code-styled run in a complex field result is written as plain text while a simple field result keeps its code span, and the claude INT folded both into this story under Q-S961-INT-58. Found by the F-X335 design contract pass 1 on 2026-11-14 and moved into S96.1 by the user under Q-S961-INT-48. Write adjacent code runs so that each reads as its own code span, or merge them into one span with the same text, whichever renders the document text as written, write nothing for an empty code-styled run, checked against pinned pulldown-cmark and cmark-gfm with an exhaustive neighbour leg. Independent review and its own labelled commit. The hash harness is expected unchanged unless a sample holds an affected run, which the plan must then declare.

### F-X338, Expand template ranges owned by a text box

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X331, F-X372
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md template ranges.

HLD 10 names one checked text box as a physical owner in which grammar 1 pairs `{% for %}` and `{% if %}` markers, but a range inside a VML or DrawingML text box refuses with `invalid template: structural or unmatched delimiter in scalar text` on the versioned route, and the document stays unchanged. Found by the F-X331 design revision 2 on 2026-11-14 and moved into S96.1 under Q-S961-INT-49, by the user's ruling that every finding in this sprint is fixed in it with the INT recommendation taken. The F-X338 design draft traced the cause to body text boxes being scanned as raw text because the raw-text pass uses story-source offsets on a re-serialized main part, and the F-X339 design contract pass 1 found a scalar such as `{{ item }}` in a body text box inside a range refusing with `missing template path` for the same reason, which this story also fixes. Establish which text boxes HLD 10 calls checked, then make a range in such a text box expand on the versioned, legacy, formatter and loop-only routes with both Word copies of an `mc:AlternateContent` text box kept equal, or, if the shapes in question are not checked, make HLD 10 state exactly which text boxes own ranges and pin the refusal for the others. Independent review and its own labelled commit. The hash harness is expected unchanged.

The separately registered callback aggregate expectation maintenance F372 must reach its actual genuine LOCAL completed provider checkpoint before this consumer claims. Original callback location remains F365public intent, copied parts and graph identities retain F331/F329contracts. No formatter behavior rollback or hidden aggregate repin belongs to the coordinate repair.

### F-X339, Evaluate loop variables inside notes and comments of a template range

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X329
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md template ranges.

A footnote, endnote or comment whose reference sits inside a template `{% for %}` range refuses with `invalid template: missing template path` when it holds the loop variable, for example `{{ item }}`, because every note and comment program is evaluated once in the root scope and a copied note replays its origin's execution. A root-scope scalar such as `{{ title }}` in the same note renders. Found by the F-X329 microscope pass 2 on 2026-11-14, present on the Base, and moved into S96.1 under Q-S961-INT-50 by the user's ruling that every finding in this sprint is fixed in it with the INT recommendation taken. Evaluate each note and comment copy in the scope of the iteration that holds its reference, on the versioned, legacy, formatter and loop-only routes, keep a note referenced outside any range in the root scope, and pin footnote, endnote and comment legs with nested ranges. Independent review and its own labelled commit. The hash harness is expected unchanged.

### F-X340, Write mail merge and bibliography source parts without redundant namespace declarations

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X334
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md scoped publication, 10-bindings-spec.md mail merge and bibliography sources.

`set_mail_merge_package` writes element literals that redeclare the Word namespace on every element through `synthetic_odso`, `field_map_elements`, `push_valued_element` and `push_relationship_element`, for example 37 redundant `xmlns:w` declarations in `settings.xml` and 3 in `recipientData.xml` for an External source with one mapping and one recipient, and `add_bibliography_source` writes 20 redundant `b:` declarations into the bibliography custom XML part. The output is valid and stable on repeat, so this is the same byte-hygiene class as F-X320 and F-X334. Found by the F-X334 design contract pass 1 on 2026-11-14 and moved into S96.1 under Q-S961-INT-51 by the user's ruling that every finding in this sprint is fixed in it with the INT recommendation taken. Make these writers declare only bindings missing from the scope they publish into, including a settings root that binds Word under another prefix, with every saved part scanned for redundant and unresolved prefixes. Independent review and its own labelled commit. The hash harness is expected unchanged unless a sample holds an affected part, which the plan must then declare.

### F-X341, Render templates whose range or condition drops the only section naming a header

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X329
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md template ranges, 04-opc-and-packaging.md scoped publication.

A grammar 1 or legacy template refuses with `invalid template: template physical owner disappeared during staging`, document unchanged, when a zero-item `{% for %}` range or a false `{% if %}` removes the only section break that names a header or footer, for example a header holding `{{ title }}` under a `loop-only` final section. The same template renders when the final section also names the header. A tagged header that the document relates but no section names is saved with its raw tags. Found by the F-X329 microscope pass 3 on 2026-11-14, present on the Base, and moved into S96.1 under Q-S961-INT-52 by the user's ruling that every finding in this sprint is fixed in it with the INT recommendation taken. Make both shapes render on the versioned, legacy, formatter and loop-only routes, remove or render a header or footer that no section names after expansion so no saved part keeps raw template tags, state the rule in HLD 04 and HLD 10, and pin header, footer, first-page and even-page legs. Independent review and its own labelled commit. The hash harness is expected unchanged.

### F-X342, Write retained run content without redundant namespace declarations

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X320
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md scoped publication.

After any model edit, the writer saves a run holding retained content with a declaration for every non-root binding that content uses, even when the part root already binds it. For example, a `w:pict` run with `v:shape` saves as `<w:r xmlns:v=...>` under a root that binds `v` after `add_paragraph`, while a plain open and save writes none. `v:rect` with `o:` attributes, `v:group`, `w:object` with an OLE object or a legacy control, a foreign run child and a `w14:` run child behave the same. After `rebuild_toc`, a later `add_paragraph` likewise redeclares `xmlns:w` on the TOC entries' `w:tabs`, and `xmlns:ns0` on the TOC field's retained runs in a part whose root binds Word as `ns0`, as the F-X334 design contract pass 2 found. Because the story editor strips those declarations, a paragraph holding such a run saves different bytes depending on edit order. Found by the F-X320 microscope pass 2 on 2026-11-14, present on the Base, and moved into S96.1 under Q-S961-INT-53 by the user's ruling that every finding in this sprint is fixed in it with the INT recommendation taken. Make the writer declare on a retained run only bindings missing from the scope it writes into, make story and model edits save equal bytes in both orders, remove the HLD 04 exception F-X320 records for these runs, and pin each retained shape. Independent review and its own labelled commit. The hash harness is expected unchanged unless a sample holds an affected run, which the plan must then declare.

### F-X343, Rebuild tables of contents, generated tables and the bibliography style in parts that start with a byte order mark

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X334, F-X340, F-X364
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md fields and generated content, 04-opc-and-packaging.md scoped publication.

`rebuild_toc` refuses a main part that starts with a UTF-8 byte order mark with `table of contents instruction XML has no start tag` or `simple heading TOC paragraph has no start tag`, `rebuild_generated_tables` refuses one with `invalid namespace owner marker`, and the bibliography style insertion refuses a `styles.xml` that starts with one with `bibliography: incomplete XML root`, although the same parts without the mark rebuild and save. Found by the F-X334 design contract pass 2 on 2026-11-14, present on the Base, and moved into S96.1 under Q-S961-INT-54 by the user's ruling that every finding in this sprint is fixed in it with the INT recommendation taken. Make every field, generated-content and style publisher account for a leading byte order mark the way the story source readers already do, in main, header and footer parts and in `styles.xml`, on `w` and non-default prefix roots, with every saved part scanned. Independent review and its own labelled commit. The hash harness is expected unchanged.

Q-S961-INT-79 records another consumer of the same physical-offset invariant: legacy_story_paragraphs still records uncorrected whole related-part positions (`crates/rdocx/src/field.rs:19678`, `:19719`, `:19725`, `:19815` on the successor prototype). Actual admitted unmarked header/footer text-box form fields enumerate and update, while the marked controls fail enumeration with XmlAttr ExpectedEq74 before the already corrected text-box span reader can complete. Close this in-contract BOM reader gap with the other F-X343 readers. An unqualified formula control and an out-of-generated-length styles fixture are invalid setup evidence, not product findings. Preserve the existing length bound and its fallback, and prove a separate valid marked append fixture.

The modeled-owner whole-part coordinate producer is supplied by F-X364, including physical child entry/exit state. Consume that actual reviewed integrated provider without a second implementation. The other F-X343 field and styles scanners retain this story's physical-coordinate and public behavior contract.

### F-X344, Import the inline HTML emphasis that Markdown conversion writes

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X335
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md Markdown conversion.

Word Markdown conversion falls back to inline `<strong>`, `<em>` and `<del>` HTML where CommonMark cannot express a bold, italic or strikethrough run as delimiters, but `Document::from_markdown` and `open_markdown` drop that HTML with a "dropped raw Markdown HTML" diagnostic, so the formatting is lost on a round trip. For example, bold italic `a`, an empty hyperlink, bold `a` and plain `a` is written `***a***<strong>a</strong>a` and imports with bold only on the first `a`. Found by the F-X335 design contract pass 3 on 2026-11-14 and moved into S96.1 under Q-S961-INT-55 by the user's ruling that every finding in this sprint is fixed in it with the INT recommendation taken. Make the importer read exactly the inline emphasis elements the writer emits, nested and alongside delimiter emphasis, keep refusing or diagnosing every other raw HTML, and prove a round trip through both converters on the F-X335 neighbour spaces. Independent review and its own labelled commit. The hash harness is expected unchanged.

### F-X345, Write ruby text in Markdown conversion

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X337, F-X358
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md Markdown conversion.

Word Markdown conversion writes neither the base text nor the annotation of a `w:ruby` run, so that text is lost from the Markdown. Found by the F-X335 design contract pass 3 on 2026-11-14, present on the Base, and moved into S96.1 under Q-S961-INT-56 by the user's ruling that every finding in this sprint is fixed in it with the INT recommendation taken. Write the ruby base text in reading order, with the annotation in a form CommonMark renders as written, and pin the neighbour cases against pinned pulldown-cmark and cmark-gfm. Independent review and its own labelled commit. The hash harness is expected unchanged unless a sample holds a ruby run, which the plan must then declare.

The current Native authoring path does keep the base text in Markdown but omits its annotation, while a schema-valid imported run-owned ruby loses both. Actual F-X345 investigation re-pins those distinct states. Q-S961-INT-78 registers the incorrect core ruby parent and import projection as F-X358, which must integrate before this consumer. F-X345 retains the base-plus-annotation CommonMark output promise and does not hide the core ownership repair inside an exporter.

### F-X346, Expand template ranges that hold legacy form fields

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X331, F-X362
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md template ranges.

A grammar 1 `{% for %}` range in the main body refuses when an item holds a legacy form field such as a FORMTEXT field with its `w:ffData`, even when no header or footer copy is involved. The F-X346 design draft found the refusal is wider: FORMTEXT and FORMCHECKBOX fields refuse in any template render, outside a range too, because each inventory pass charges their field work again with no argument allowance. Found by the F-X331 design contract pass 3 on 2026-11-14, present on the Base, and moved into S96.1 under Q-S961-INT-57 by the user's ruling that every finding in this sprint is fixed in it with the INT recommendation taken. Make text, check box and drop-down form fields expand inside a range on the versioned, legacy, formatter and loop-only routes, give each copy's form field and its bookmark a distinct name in the way F-X331 renames bookmarks, keep a form field outside any range unchanged, and pin each kind. Independent review and its own labelled commit. The hash harness is expected unchanged.

### F-X347, Keep settings children in the Word namespace under a group that rebinds w

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X340
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md scoped publication, 10-bindings-spec.md document settings and mail merge.

The settings model writes `w:` children bare under a settings group whose start tag rebinds `w` to another namespace, so the children land in that foreign namespace and are lost on reopen. A `docVars` group declared as `<ns0:docVars xmlns:w="urn:foreign-w">` loses both a new `set_document_variable` value and the retained producer variable, and a `mailMerge` group declared the same way loses its main document type and data type after `set_mail_merge_package` and saves without its required `w:mainDocumentType`. Found by the F-X340 design contract pass 1 on 2026-11-14, present on the Base, and moved into S96.1 under Q-S961-INT-59 by the user's ruling that every finding in this sprint is fixed in it with the INT recommendation taken. Make every settings group writer resolve the Word namespace at the group it writes into and declare or prefix its children so they stay in the Word namespace, keep retained children intact, and pin document variables, mail merge and every other rewritten group under a rebinding start tag. Independent review and its own labelled commit. The hash harness is expected unchanged.

### F-X348, Leave external hyperlink anchors unrenamed in template ranges and rich merge

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X331
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md template ranges and rich merge, 04-opc-and-packaging.md scoped publication.

A qualified Word `hyperlink` carrying a qualified relationship `id` preserves its Word `anchor` when copies rename a same-spelled local bookmark. Relationship-id presence takes precedence, independently of value, target mode/type or successful graph resolution. Existing graph admission/refusal stays unchanged. Only a hyperlink without that qualified id follows the local bookmark rename. Apply the same rule to reference collection and byte-range patching on every template route and in rich merge, with actual owner-specific relationships and local positive controls. Q-S961-INT-60 records the F-X331 design finding moved into S96.1 under the user's all-findings ruling. Independent review and its own labelled commit are required. The hash harness is expected unchanged.

### F-X349, Keep no-break and soft hyphens in field result text

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X337
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md Markdown conversion and text extraction.

The field display projection in rdocx-oxml (`CT_R::content_text`) writes nothing for a no-break hyphen, a soft hyphen or a positional tab inside a run of a complex field result, so every reader of that projection, Markdown conversion included, loses them, while the same characters outside a field are kept. Found by the F-X337 design revision 2 on 2026-11-14, present on the Base, and moved into S96.1 under Q-S961-INT-61 by the user's ruling that every finding in this sprint is fixed in it with the INT recommendation taken. Project both hyphens and the positional tab into a field's display segments the way the plain run readers do, check every consumer of that projection, and pin field result legs in Markdown conversion and text extraction. Independent review and its own labelled commit. The hash harness is expected unchanged unless a sample holds an affected field result, which the plan must then declare.

### F-X350, Render templates that hold argument-free complex and simple fields

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X346
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md template rendering.

A template render refuses when the main body holds a complex field with no argument, such as a PAGE field, because each template inventory pass recomposes the body and charges every field again while an argument-free field gets too small an allowance to cover that. Found by the F-X346 design draft on 2026-11-14, present on the Base, and moved into S96.1 under Q-S961-INT-62 by the user's ruling that every finding in this sprint is fixed in it with the INT recommendation taken. Make argument-free complex and simple fields in the body, in headers and footers and inside ranges render on every route with bounded source work, and pin PAGE, NUMPAGES, DATE and SECTION legs. Consume qualified inventory borrowing rather than increasing a quota or waiving actual production. Independent review and its own labelled commit. The hash harness is expected unchanged.

Q-S961-INT-86 extends this existing owner to the observed simple PAGE counterpart. The authenticated current-source feasibility has27body/range refusals, including3simple PAGE routes, and24corrected outside-related complex controls that render. Other simple built-in placements remain unverified matrix obligations, not new claimed failures. One formatter callback before the late simple PAGE refusal is disclosed without claiming a separate callback-atomicity defect. This is one shared inventory/work invariant, not a duplicate feature or a finding declared fixed by registration. Actual F346/F362 provider closure and separate acceptance remain required.

### F-X351, Import the line breaks Markdown conversion writes in headings and table cells

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X344
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md Markdown conversion.

Word Markdown conversion writes a line break inside a heading or a table cell as `<br>`, but `Document::from_markdown` and `open_markdown` drop it as raw HTML, so the break is lost on a round trip. Found by the F-X344 design draft on 2026-11-14, present on the Base, and moved into S96.1 under Q-S961-INT-63 by the user's ruling that every finding in this sprint is fixed in it with the INT recommendation taken. Make the importer read exactly the `<br>` the writer emits in those contexts as a line break, keep diagnosing every other raw HTML, and prove the round trip. Independent review and its own labelled commit. The hash harness is expected unchanged.

### F-X352, Render nested template ranges whose inner array is empty

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X339
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md template ranges.

A nested `{% for %}` range whose outer body holds only the inner range refuses with the internal `document fragment main body is empty` when one inner array is empty, for example `groups: [{name: A, items: []}, {name: B, items: [b1]}]`, while the same template renders when the outer body also holds a paragraph. Found by the F-X339 design contract pass 1 on 2026-11-14, present on the Base, and moved into S96.1 under Q-S961-INT-64 by the user's ruling that every finding in this sprint is fixed in it with the INT recommendation taken. Make an empty inner iteration contribute nothing on every route, keep a genuinely malformed template refusing with a named error, and pin nested body, row and cell legs. Independent review and its own labelled commit. The hash harness is expected unchanged.

### F-X353, Align template copy field credits with XML spans and quoted switches

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X331, F-X360, F-X362
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md scoped publication and preserved XML, 10-bindings-spec.md template range copies and Field work.

The independent F-X333 contract pass 4 found a new quoted-tooltip switch mismatch under Q-S961-INT-65, and retained D2 on entity-spelled complex instruction text. A copied header with a scalar beside HYPERLINK whose tooltip contains a standalone local-target switch refuses with the named Field ledger error, while otherwise identical switch-order and plain-tooltip controls render. The credit reader splits on whitespace, while the importer groups quoted words. For complex instruction text spelled with XML quote references, the credit reader derives a whole unescaped element while the importer edits physical Text and CData spans and leaves GeneralRef boundaries outside them. The two derivations disagree about the emitted interval. The review and paired controls are recorded in .claude/reviews/F-X333-design-contract-pass-4.md. No native Word result is inferred.

Own the bounded scoped field-copy credit provider extracted from the F-X333 draft, including its admitted-origin, once-per-published-copy, rename-delta and sticky-refusal rules. Derive credit from the actual copied instruction event stream and the same quote-aware whole-word target-slot policy as the importer, preserving non-reference tooltip bytes, lexical entities and unrelated XML. Pin the proposed exact crate-public scoped operation signature in the design. Keep crate dependency direction intact, and do not hide a mismatch by increasing an allowance or borrowing another field's credit.

Use literal and entity-spelled, split and unsplit complex instructions, simple fields, both switch orders and a no-kept-bookmark-name control. Every formerly declared F-X333 backend unit and mutant obligation moves to this provider, without dropping any acceptance. F-X333 retains Native importer adoption and the complete end-to-end consumer criteria after actual F-X331 and F-X353 completion. This provider split is the INT recommendation adopted under the user's standing instruction to register and fix every finding in S96.1 without another question. The new finding is registered, not fixed or approved. Independent review, actual predecessor RED/fixed GREEN and its own labelled behavior commit remain required. The hash harness is expected unchanged.

### F-X354, Write generated note items with only destination-missing namespace bindings

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X342
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md namespace scope, preserved XML and scoped publication.

The F-X342 design probe confirms that adding a footnote with retained VML picture content emits redundant Word and relationship namespace declarations on the generated note item. The source closes the serialized note against its complete source-root scope before appending it under the existing destination root (`crates/rdocx/src/document.rs:18241`, `crates/rdocx/src/document.rs:32679`, `crates/rdocx/src/document.rs:32701`). The F1-footnote-pict witness and XML are retained in s961-f342-design-1 custody. Both declarations repeat bindings already in scope. Existing producer note XML remains outside this finding.

Close newly generated footnote and endnote fragments against the actual destination root scope. Preserve every required foreign or rebound binding, source accounting, atomic refusal and note identity. Pin ordinary and scoped additive routes, retained content and shared endnote-helper controls. This is separate from F-X342 retained run and paragraph-property emission. Independent design, actual predecessor RED and fixed GREEN, microscope and its own labelled behavior commit remain required. Declare any intentional sample delta before verification, never re-record the baseline.

Registered under Q-S961-INT-66 by the standing user ruling to fix every S96.1 finding and adopt the INT recommendation without another question. Registration is not implementation or acceptance.

### F-X355, Give retained-content publication the final modeled-owner namespace scope

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X342
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md namespace scope, preserved XML and scoped publication.

The F-X342 V4 and V6 to V9 probes confirm redundant retained-run declarations after paragraph namespace replay. Body items are written before final nested namespace owners are replayed (`crates/rdocx/src/document.rs:11696`, `crates/rdocx/src/document.rs:32992`, helper `crates/rdocx/src/document.rs:4823`). A generated closure can therefore repeat a final paragraph binding, or survive after its unused conflicting binding disappears. Foreign-namespace controls remain correct and rule out indiscriminate stripping. Witnesses and emitted XML are retained in s961-f342-design-1 custody.

Make retained run and paragraph-property publication use the final modeled-owner namespace scopes consistently with namespace replay and producer-scope preservation. Remove only redundant generated closures, preserving every binding required by local rebinding and all unmodelled producer XML. Pin both edit orders and reopened output, aliases, absent, same and different bindings, and the V4 and V6 to V9 controls. F-X342 explicitly owns only currently emitted scopes, so this is a separate precise design. Independent design, actual predecessor RED and fixed GREEN, microscope and its own labelled behavior commit remain required. Declare any intentional sample delta before verification, never re-record the baseline.

Registered under Q-S961-INT-67 by the standing user ruling to fix every S96.1 finding and adopt the INT recommendation without another question. Registration is not implementation or acceptance.

### F-X356, Make closed-stdout CLI checks wait for a pipe with no reader

**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md CLI error reporting.

The existing signature CLI I/O test spawns a child with piped stdout and only then drops its reader (`crates/rdocx-cli/tests/integration.rs:7752`, `crates/rdocx-cli/tests/integration.rs:7759`, `crates/rdocx-cli/tests/integration.rs:7768`). A scheduled child can finish writing before that drop, leaving the unsigned verdict exit1 with empty stderr and failing the required Error prefix. F-X337's first full CLI run failed this assertion, while an isolated run and a second full129-test run passed on the same frozen source. A separate actual40-call probe on that binary observed10of10 calls with a delayed reader close return the verdict with empty stderr, while30earlier-close calls reported Broken pipe. The observed failure is a test synchronization defect, not evidence of changed Markdown output.

Arrange the existing test's stdout pipe with no reader before the child can write, using concrete portable standard-library facilities where possible. Preserve all four sign/verify and text/JSON cases, input immutability, valid signed-package publication and exact error exit/panic assertions. Inspect other tests for the same assumption and repair applicable call sites within the approved design. Prove the original early/late scheduling discriminator, then fixed behavior, without sleeps as synchronization or relaxed assertions. No new source module, public API or dependency. Independent design and microscope are required, and the hash harness must remain unchanged.

Registered under Q-S961-INT-72 by the standing user instruction to fix every S96.1 finding and adopt the INT recommendation. Registration is not implementation or acceptance.

### F-X357, Write full styles parts without redundant generated namespace declarations

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X342
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md scoped publication and preserved XML, 10-bindings-spec.md styles and generated content.

The interrupted F-X343 draft records that a full styles rewrite repeats Word namespace declarations on retained docDefaults and property/style children, even though CT_Styles::to_xml binds Word on its root (`crates/rdocx-oxml/src/styles.rs:1801`, `crates/rdocx-oxml/src/styles.rs:1811`, `crates/rdocx-oxml/src/styles.rs:1819`). Its original marked-source G1 and BOM-T4 outputs contain30redundant declarations. Current round_trip_styles explicitly expects added declarations after reserializing imported defaults and Heading1 properties (`crates/rdocx-oxml/src/styles.rs:2683`, `crates/rdocx-oxml/src/styles.rs:2691`). F-X343 repairs marked append eligibility, so those fixtures stop reaching the full writer, but that does not repair the same writer when a non-append edit legitimately requires it. This is outside F-X342's retained run and paragraph-property scope.

At full style publication only, an actual selected qualified modeled style/default/property replay root may omit a namespace attribute when its actual emitted parent binds that exact prefix to the same decoded URI, including an original redundant producer declaration. Delete only that attribute and one validated preceding separator. Preserve every other byte, required foreign or rebound bindings, all unselected duplicates, unknown and opaque regions, attributes, descendants, schema order and source/resource accounting. Source and fragment publication remain conservative. This is an explicit selected-root preservation exception, never generated-origin inference. Cover imported defaults, paragraph/run/table style properties and other retained style children actually reached by the full writer, both low-level serialization and Native edits that force the full path without a byte order mark. Keep legitimate full-writer fallback and append behavior distinct. Re-pin only proven affected expectations, with old-source RED, fixed GREEN and precise negative controls. No blind declaration stripping or forced append is permitted. Re-evaluate sample effects on the actual integrated provider and declare every intentional delta before verification, never re-record the49-entry baseline. Independent design, microscope and its own labelled behavior commit remain required.

Registered under Q-S961-INT-73 by the standing user instruction to fix every S96.1 finding and adopt the INT recommendation. The historical F-X343 outside finding was previously unregistered. This registration is not implementation or acceptance.

### F-X358, Place ruby under its actual run owner and retain its imported base text

**Sprint**: S96.1
**Size**: L
**Depends on**: none
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md ruby ownership and preserved XML, 10-bindings-spec.md paragraph text and ruby authoring, ISO/IEC29500-1 ruby and run content.

F-X345 investigation confirms an incorrect existing parent assumption. `Paragraph::add_ruby` stores a base run and paragraph annotation (`crates/rdocx/src/paragraph.rs:1081`), and the paragraph writer opens ruby directly before writing that run (`crates/rdocx-oxml/src/text.rs:22710`). Actual fresh public authoring saves w:ruby under w:p. The existing HLD04 paragraph at1803 and ruby.rs module comment also call it a paragraph sibling. Microsoft's Open XML SDK3.0.1 Ruby remarks reproduce the ISO example with ruby inside w:r and name only run parents: https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.ruby?view=openxml-3.0.1 . A separate actual Native import of that run-owned shape returns text LR and no typed ruby for source L, base BASE, annotation ANNO, R, while the unsupported paragraph-owned shape returns LBASER and one annotation. Source, actual XML, executable and hashes are preserved under s961-f345-feasibility. This is a schema ownership and imported-text fault, separate from F-X345's Markdown annotation policy.

Make modeled ruby parse and publish at its actual qualified run owner, including source run properties and surrounding run content. Preserve the public paragraph ruby operations unless the approved design explicitly justifies an exact compatibility change. Inventory every applicable paragraph, hyperlink, revision, content-control and field publisher, split/insert/move/clone and source-range remapping consumer before choosing representation. Preserve unmodelled producer XML verbatim and unsupported legacy shapes as appropriate, with no silent migration or attribute loss. Pin schema-valid imported and freshly authored owners, inherited and explicit formatting, mixed neighbouring run items, base text/search/redaction, annotations, save/reopen and existing qualified explicit-property geometry, with every required implicit-default geometry change declared and independently reviewed. Confirm XML parent/content order independently from permissive reopen. Compose the final F-X286 Source/resource and NativeAll/PythonAll obligations without creating a dependency cycle on its final measurements. All affected bindings, native qualification and expected sample deltas remain explicit, never re-record the49-entry baseline. Independent design, actual RED/GREEN and repeated microscope are required.

Registered under Q-S961-INT-78 by the standing user instruction to fix every finding and adopt the INT recommendation. Registration selects no new public type, API, module or implementation. F-X345 follows this actual provider before its own Markdown behavior repair.

Q-S961-INT-80 records the second confirmed schema cause inside F-X358: fresh add_ruby initializes properties=None (`crates/rdocx/src/paragraph.rs:1085`), and actual authored.xml contains no rubyPr. The official SDK v3.0.1 schema at commit77bd9e991740fe4f2efb4fc1c8f85c91de3cf2ac requires rubyPr, rt and rubyBase in sequence. Ruby properties require rubyAlign, hps, hpsRaise, hpsBaseText and lid, with dirty optional. Root read the pinned generated particles and the actual Native XML. The designer must choose and prove an exact default/materialization policy before approval, preserving complete imported properties and actual qualified geometry. A parent wrapper alone is insufficient. No arbitrary fixed font/raise/language defaults or silent API compatibility change are selected by registration. Primary immutable schema: https://raw.githubusercontent.com/dotnet/Open-XML-SDK/77bd9e991740fe4f2efb4fc1c8f85c91de3cf2ac/data/schemas/schemas_openxmlformats_org_wordprocessingml_2006_main.json , SHA-256 b29e60a07afc3e0a4695eecca6c2a7a35070eb81f53a2f11033c6df6f946212b.

### F-X359, Reuse exact surviving heading-fragment bookmarks on repeated TOC rebuild

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X343, F-X366, F-X371
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md supported TOC rebuild and no-op publication, 12-testing-strategy.md exact surviving boundary-fragment bookmarks and repeat/reopen.

Repeated rebuild of unchanged supported TOC end-heading inputs retains another bookmark pair each time and redirects the entry to the new name. Actual attributed Base and frozen F343fixed executables, w/ns0 forms and four successive rounds each, yield5,6,7,8bookmark starts and targets_Toc5,_Toc6,_Toc7,_Toc8. Each further main XML grows67bytes. This predates F343. Canonical field.rs:3800-3805 excludes every TOC boundary heading from whole-paragraph target reuse, then:3826-3834 allocates a fresh pair. The strict whole-paragraph predicate at:12075-12079 correctly rejects a generated target that encloses only surviving Omega after the field-end run. Removing that predicate is unsafe, but there is no separate exact-fragment eligibility/reuse path. The generated pairs remain matched and links resolve, so this finding is retained identity growth, not a dangling-link or measured RSS claim. Independent investigation8cd5d75d authenticates all16saved XML observations and allocation-branch label1a5229ee in its actual immutable JSON. Registered under Q-S961-INT-81 by the user's standing ruling to fix every finding and adopt the INT recommendation.

Qualify and deterministically reuse existing complete bookmark pairs that exactly enclose the selected surviving heading fragment under its actual accepted owner and physical field boundaries. Preserve whole-paragraph strictness, source/namespace accounting, duplicate/malformed/crossing rules and all original or already retained markers. No prefix-based deletion, guessed text equality or borrowed owner coordinate. After the first required repair, unchanged eligible fragment rebuild/reopen must keep target and marker count stable with zero new allocations, and retain valid hyperlink/PAGEREF references. Cover begin/end boundaries, aliases/BOM, wrapped markers, multiple exact pairs and TOCs, changed fragments, partial/foreign/refused controls and original marker preservation. Keep current hyperlink+PAGEREF, hyperlink-only and target-free policy. Normal design, actual RED/GREEN, discriminating reuse/strictness mutants, independent review and its own labelled behavior commit are required. The49entry hash baseline remains unchanged and must never be re-recorded. No new public API is selected by registration.

Q-S961-INT-99 belongs to existing F359A12/A5/B3. Unchanged live and reopened rebuilds both retain admitted page-target behavior and stable fragment identity. Resolve current-source, model and authored-name reservation correspondence without replacing live acceptance, removing PAGEREF or changing Source budgets. The distinct actual live unresolved-target refusal remains required remediation alongside reopened repeated growth.

The separately qualified Native registry permutation refusal is owned by Q105/F371. This consumer requires its actual reviewed genuine LOCAL completed source ancestor before claim. Existing fragment eligibility, retained markers, page references, Source work and all original live/reopened acceptance remain unchanged.

### F-X360, Preserve unquoted UNC hyperlink locations during copied-reference remapping

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X331
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md template first-copy references and external HYPERLINK target preservation, 04-opc-and-packaging.md source-preserving copied field publication.

The current integrated reference-slot reader treats an unquoted UNC filename beginning with two backslashes as an unknown switch (`crates/rdocx/src/field.rs:15214-15227`). Its external-target guard at:15232-15238 then misses that filename, and collection at:15126/remapping at:15884 follows the local-location operand as a document bookmark. Actual Native82c4fromF356claimde1, which includes F331fieldb8, runs32calls across versioned/legacy/formatter/rich-sections. Four UNC filename positions each yield wrong second-copy location remaps,16wrongoutputs, while quotedUNC/URL/local-only/REF controls give16correctoutputs. Exact canonical-helper reproduction14cases/5wrong is separate evidence. Independent investigationd46f914a authenticates388Nativepre/post inputs and preserves the actual namespace-qualified XML, bookmark names and instruction bytes. This registration establishes the current fault, not its introduction date or a native Word navigation result.

Under Q-S961-INT-82 the standing user instruction adopts this bounded successor to the F331A17/A18 invariant after its already recorded LOCAL completion. Recognize an actual unquotedUNC filename as a positional external HYPERLINK operand regardless of position around local/tooltip options. Preserve existing parsed option arity, quoted escapes, physical spans, local-only behavior and other field kinds. An option operand must retain its role, so no global anyUNCword exemption or blanket unknown-switch rewrite. Keep external locations and unrelated bytes unchanged while copied local references still follow their own bookmarks. Cover actual BaseRED/fixedGREEN on all three template routes and rich per-record/section consumers, quoted/unquoted/ordinary/local/unknown-option controls, simple and split/entity complex instructions, applicable body/header/footer owners, exact output paths and Sourcecredit/refusal boundaries. F353 follows actual F360 and adopts the same shared slot policy, with its existing owner/event obligations unchanged. No new API/module/file is selected. Normal design, precise semantic mutants, scoped checks, independent microscope until0defects0smells0nitpicks and a separate labelled behavior commit are required. Never re-record the49entry baseline.

### F-X361, Reuse template Source buffers for byte-identical edit plans

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X331
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md bounded scoped Source publication and no-op preservation, 10-bindings-spec.md staged template transactions.

Native apply_shared_template_source_edits and apply_template_source_edits return the original Source only for an empty edit vector (`crates/rdocx/src/document.rs:7343-7363`). Nonempty identity replacements reach apply_borrowed_template_source_edits:7367-7384 and compose a replacement buffer despite unchanged bytes. Root confirms exact canonical helper text in the retained paired discriminator. Base executable55ee0d38 exits101 for same_arc=false and consumes extra copying work, baseline245/noop122 successful charged-copy iterations. Candidate5246cb19 exits0 for same_arc=true and baseline245/noop245, with real122/mixed122 unchanged. Both use the identical explicitly pinned F353prototype libraries, no quota change. Three invalid/overlap controls refuse before filtering, entity-versus-literal byte changes remain real and foreign Source stays foreign on producing use. This establishes the helper-local waste, not a canonical Native benchmark or the cause of all related template refusals. Registered as Q-S961-INT-83 under the standing user instruction.

Validate all original edit ranges, ordering and overlaps before filtering exact byte-identical replacements. Preserve insertion ordering and existing errors, including invalid overlapping identity edits. Empty-result shared plans retain the actual Arc and owned plans retain their actual Source with no new materialization. Source identity/roles and sticky refusal are not renewed or cleared. Real/mixed changes keep current charged production, lexical differences remain changes, and no namespace/value normalization is added. Port the discriminators to existing document.rs tests on actual current Source, including empty/all-noop/real/mixed/invalid/foreign/authority and byte-count controls, precise mutants and exact restoration. Independent review and its own labelled behavior commit are required. No public API/crate/module/file is selected. Expected49entry baseline unchanged, never re-record it. The large F353paired Native failure counts were unchanged by this prospective optimization, so do not treat this story as their acceptance gate or silently ship it in the lower-only provider.

### F-X362, Borrow qualified template inventory Source ranges without duplicate materialization

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X331, F-X363, F-X393
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md bounded Source publication and authority, 10-bindings-spec.md checked template owners, source coordinates, original formatter locations and staged publication.

Current copy_template_source_range composes and finishes a byte vector for inventory (`crates/rdocx/src/document.rs:19334`), and retain_template_source_range separately composes the same range into a Source (:19350). prepare_template_source_programs_in at:19458-19459 and:19491-19492 pays both for one owner, with item copies at:19611/:19636. TemplateProgram already stores rawVec plus SourceArc (`crates/rdocx/src/template.rs:44-45`), while items store rawVec alongside absolute ranges (:61/:65). Actual F353composed Native failure traces reach these exact functions through repeated all-related inventory on replay/canonicalization. Root proves all three executed bodies equal canonical db5c0e19, hashes15163d3f/88d6560e/5cca830e. Exact-key grants are finite and correctly exhaust after the recorded9860/9917/184copy sequences. Those are composed-producer observations, not a new canonical timing/RSS result. Registered under Q-S961-INT-84 to close this shared inventory-copy rule once, before F353/F346 and indirectly F350.

Use an actual qualified parent SourceArc and validated absolute owner/item range to borrow read-only inventory bytes, retaining an owned vector only for the existing unscoped fallback. Do not store an empty raw vector as if it were real data. Audit every raw/source consumer, root-relative offset, actual emission range and callback original location. Namespace closure, paired aliases, part/owner identity, BOM coordinates and template grammar stay unchanged. Retaining the full parent does not grant its unrelated Original/current authority to a selected child. Actual output/import/repeat production must select the proved range through charged producers, with no fresh ingress or name-based provenance recovery. Body-source reuse requires actual current model/package/operation qualification, using existing Source carriers and equality where adequate, or a precisely justified private current-model witness. The opening token alone is not a current-version token. Unproved source remains refused or uses its existing genuinely unscoped boundary, never a silent scoped literal fallback.

Normal design must name every Program/Item caller, current model/storage invalidation rule and source-role boundary before approval. Actual BaseRED/fixedGREEN must cover zero-copy qualified inventory, unchanged bytes/AST/callbacks, real paid writes, stale model/package, foreign/current/generated sources, range/owner violations, nested/alternate/control/table/note/header/body contexts and applicable current F329/F331 expectations. Qualify real counts at repeated model versions and growing owner sets without assuming linear complexity from one sample. F346/F350 remain their public form/argument-free-field acceptance owners. Independent contract/microscope, meaningful mutants, source restore and an explicitly approved genuine LOCAL provider gate are required before formal consumers start. Final Source/resource/native/binding/risk union remains due,49entry baseline never re-recorded. No new public Source API/module/file is selected by intake.

### F-X363, Use physical template table-child offsets in BOM parts

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X331, F-X364, F-X365
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md exact-input BOM displacement and preserved Source, 10-bindings-spec.md checked template body/related/table owners and staged rendering.

template_direct_table_children (`crates/rdocx/src/document.rs:19251-19320`) records reader positions without the existing exact-input BOM displacement, then passes them to physical namespace and owner consumers. Actual F362 test fixture table/row/cell positions134/141/147 become map key131 and row138, causing both scoped and unscoped preparation to refuse with missing namespace offset138. Both plain counterparts pass. Eleven complete executed scanner/callee bodies, including namespace and owner readers, exactly equal canonical8c69cdfb, and the fixture hash is43cf94ce. The composed unit artifact eb8a27d6 and source/log receipts retain this observation. This is not a separately rebuilt canonical Native gate, nor a Source carrier regression. Registered under Q-S961-INT-87 by the standing instruction to fix every finding and adopt INT recommendations.

Compute the existing story_xml_source_displacement once for this actual whole input and translate every recorded before/after position that indexes that input. Preserve fragment-relative story_element_end behavior and existing table-child/opaque/namespace admission. Do not strip BOMs, normalize raw bytes, add a constant to local fragments or recover source identity by value. Prove table keys, row and preserved-child ranges against independently located actual bytes, including empty/end events, aliases, nested tables, control/foreign/opaque content, multibyte text and interior U+FEFF. Exercise actual Native scoped and unscoped preparation and admitted nested table/range rendering with plain/marked body/header/footer partners, save/reopen, source/refusal and callback policy. Keep unsupported/malformed input behavior unchanged. No public API, file/module, allowance or output baseline change is selected.

F309's ordinary story-offset implementation is already integrated source, with its own retained final debt. F343 keeps its separately approved generated/style scope. This bounded table-template successor does not erase either history or claim their final acceptance. F362 must consume the actual approved LOCAL F363 checkpoint before claim and re-pin its proposed private carrier. A source-aware direct/public regression, actual predecessor RED/fixed GREEN, meaningful precise mutants, independent contract/microscope until0defects0smells0nitpicks and a separate labelled behavior commit remain required. The49entry hash baseline is expected unchanged and never re-recorded. Final integrated Source/binding/Word/native/risk/compatibility union remains pending.

Q-S961-INT-98 registers implementation microscope pass1S1under existing F363A1: exact242byte original fixture43cf94ceand239byte plain partner e2b45d77are not yet asserted formally, despite the broader matrix. Keep physical134/141/147table/row/cell obligation. Adopt test-only exact-input independent boundaries and original-helper semanticRED/fixedGREEN, preserve all original five tests/fourmutants/evidence, and require actual clean independent pass2before integration/LOCAL. This is existing acceptance remediation, no new product scope, API, allowance or duplicate story. Final gate debt remains.

### F-X364, Use physical modeled namespace-owner spans in BOM parts

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X331
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md exact-input physical BOM offsets, retained namespace-owner and Source preservation, 10-bindings-spec.md existing checked template publication and save/reopen.

modeled_owner_piece_spans (`crates/rdocx/src/document.rs:3660-3795`) records bare quick-xml positions, while namespace_owners_from_spans at4511 slices the actual whole input and calls namespace_owner_markers at4253. Actual rendered plain output772bytes is accepted. Adding only EFBBBF yields physical table94..418 but reported91..415, whose slice truncates the closing tag and refuses with invalid namespace owner marker: tag not closed. Actual observer91297f2e/source5d451910 and five complete function bodies authenticate canonical2753bd71 applicability in the composed Native artifact. This became reachable after the isolated F363 table-child repair. The composed public body matrix is24plain successes,6marked successes and18marked refusals, not full GREEN. Registered under Q-S961-INT-90 by the user's standing instruction to fix every finding and adopt INT recommendations.

Compute the existing story_xml_source_displacement once for the exact whole input and translate every start/end used as physical ranges or child entry/exit coordinates. Preserve modeled owner/body/child eligibility, alias/rebinding/opaque/declaration rules, namespace markers and logical snapshots, parser errors and actual paid source work. Fragment-relative readers keep their current coordinates. Do not strip a leading mark, add3to every input, adjust only a slicing consumer or repair owner correspondence by text/part-name equality. Independently assert exact physical owner slices against original bytes for Start/Empty/End, nested owners, plain/marked declaration/alias/multibyte/interior FEFF and head-child-tail projection. Keep invalid/ineligible child controls and original raw/XML/snapshot semantics. Prove namespace-marker discovery and admitted public template mutation/save/reopen routes with the actual F363 composition while retaining ordinary marked document/owner controls. Invalid unmarked Base fixtures confer no new admission.

F364 is a separate provider before F363's actual LOCAL public gate and therefore before F362 claim. F363 still owns only its table-child scanner. Approval needs actual prototype proof, meaningful precise mutants/restoration and independent contract review. Implementation needs actual claimed canonical Base RED/GREEN, scoped checks, HLD04/HLD10 and independent microscope until0defects0smells0nitpicks. A genuine LOCAL provider checkpoint must be explicitly approved and integrated as the consumer ancestor. Existing F309/F343 histories stay intact, all final Source/binding/native/Word/hash49/compatibility riders remain due, and no baseline may be re-recorded.

### F-X365, Return original qualified paragraph locations from template formatting

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X331, F-X364
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md Native template formatter original-paragraph contract, 04-opc-and-packaging.md checked story identity and Source/publication boundaries.

Q-S961-INT-95 registers a confirmed canonical callback defect found while adding F363A5's missing full original ContentLocation assertion. Actual plain/no-declaration main input with a q Word prefix renders two table-cell values and two callbacks successfully, but both callback locations differ from the qualified original paragraph and resolve as Story::Stale on the unchanged initial document. The w control returns the original full location and both lookups succeed. Public stories/story_items project the canonical modeled w owner, while first template inventory retains raw q ingress. Both identities name the same physical original cell, but raw-byte fingerprints differ. Existing helper correspondence and callback delivery must preserve the public checked original identity, not leak a different internal source-view identity.

The real public consumerfe4243bc and original library475bbecc are bound to the actual canonical F340/F361 source build. Compilation and execution both exit0 as an observation carrier, not semantic GREEN for the two bad q callbacks. All408catalog artifact and358Source hashes match before/after. Full original13937557180475538031 versus returned1692625901607099267 is observed for both q callbacks, with all other location axes matching. The initial original snapshot resolves and contains the original scalar text, rendered content/count/path/occurrence remain correct. This proof uses unchanged canonical public APIs and is distinct from the private F353/F362 composition.

The Native formatter retains the actual original document's qualified ContentLocation before first template ingress/publication and transports it through checked physical-owner correspondence to each formatter delivery. Its operation-local public read projection uses an isolated current pre-ingress cache snapshot, preserving frozen Field input records and granting no Source authority. The provider consumes the actual completed F331 and F364 mechanisms and current F342 input policy, while preserving intervening F360 reference behavior. Cover main body, cell and any admitted nested or checked owner reached by the same rule, plus related-story positive controls. Compare full equality and actual original-document lookup, across aliases, namespace/declaration forms, applicable marks, zero/one/many expansion and direct/current-model mutation states. Preserve final physical order, path/occurrence, output text/properties, atomic callback failure and all nonformatter behavior. Current known Source refusals keep their separate named owners.

Do not zero fingerprints, weaken stale-owner validation, normalize raw XML to change the test, guess owner by equal text or part name, recover Original source from byte equality, or grant callback metadata Source/writer authority. Identify the smallest existing Native seam and actual physical-owner/model correspondence, with no assumed new API or broad cache. Any additional serialization/read work must be explicit and bounded, with actual Source/resource roles and copy allowances unchanged. F365 does not depend on its F363/F362/F353 consumers.

Actual normal design and independent contract closure, claimed canonical semantic RED/fixed GREEN, meaningful physical-owner/callback/state mutants, affected strict scoped checks, HLD impact and independent microscope until0defects0smells0nitpicks remain required. F363 must consume the actual reviewed integrated genuine LOCAL provider before claiming its full original-callback gate. No plan is approved or fix claimed by registration. Saved sample bytes and49hash baseline are expected unchanged, no baseline re-recording. All final Source/binding/native/Word/CI/SemVer/risk gates remain pending.

### F-X366, Bound staged output preparation through nested revisions

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X367
**Test gate**: regression
**Spec reference**: 04-opc-and-packaging.md staged publication, Source and resource boundaries, 10-bindings-spec.md supported revision owners and staged TOC rebuilding, 12-testing-strategy.md authenticated bounded observations.

Q-S961-INT-100 owns investigation and repair of staged Native preparation on a small nested-revision input. Preserve supported input admission or its existing explicit refusal, exact output, current Field and source correspondence, resource limits, callback and failure atomicity. Locate and repair the shared preparation invariant before treating the dependent TOC fragment index as complete. No new depth cap, weakened quota, skipped fixture, discarded provenance or bypassed preparation is selected.

The discriminator is the exact1815-byte fixturebd589f2d with31nested revisions. Actual current F359prototype and its exact pre-index predecessor both construct the document, enter first public rebuild and fail to return within the same45-second supervisor bound. A literal-marker-only predecessor diagnostic completes cloning and enters prepare_staged_package(None), without returning before the bound. XML capture, TOC scanning, layout and fragment indexing are unreached. Complete prepare_staged_package_in body234ae1cb equals current canonical source. This is bounded noncompletion and static applicability, not a fresh canonical execution, identified inner cause, infinite-loop proof or final performance measurement.

Normal design must identify the actual inner stage and causal rule, then name all affected public consumers and current-model/source states. Preserve the existing fixture and historical failed runs. Require actual predecessor discrimination, repaired expected output or existing justified refusal, neighboring depths and owner shapes, semantic work controls, relevant strict scoped checks and meaningful mutants. Independent contract and microscope passes until0defects0smells0nitpicks, a separate labeled behavior commit and genuine integrated LOCAL provider gate precede F359claim. All final Native/Python/Word/Source/hash49/CI/SemVer/RSS/timing riders remain pending. No public API, module, file or allowance change is approved. Never re-record the49-entry baseline.

### F-X367, Bound shared-owner reuse checks

**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: 03-architecture.md immutable owner sharing, 04-opc-and-packaging.md current owner and Source proof boundaries, 10-bindings-spec.md staged Native publication, 12-testing-strategy.md authenticated semantic and work evidence.

Q-S961-INT-101 owns investigation and repair of repeated owner-facts work selected during staged publication. Diagnostic6 on the unchanged1815-byte nested31 input completes model equality and reaches BodyContent::owner_facts_reusable_by_value on block2 in the second serialization, without returning before the whole probe's45-second deadline. Both serializer entries have kept=true and template=false. All alignment comparisons return true. The first serializer's owner-fact calls also return. There are no per-stage timings or internal visit counts, so this does not establish the time of one call or an exact complexity theorem. Actual compiler0, verified own child termination/reap and immutable manifest43db2fb2 preserve that distinction.

The complete lower document27d5427f is identical to current canonical source. Its predicate uses a pending owner stack and traverses typed revision paragraphs plus legacy nested revisions. Repeated shared-owner traversal is a source-supported cause to discriminate, not yet a measured work total. Adopt the INT recommendation for bounded operation-local handling of repeated borrowed owners while preserving the exact original Boolean, field/bookmark/tab refusal, raw acceptance and early-return policy. An identity key may describe a current borrowed owner and never grants Source, writer, role or work authority. No persistent cache, guessed success, new depth cap, quota, validator, payload clone or input refusal is selected.

Normal design must prove the concrete safe owner graph, original semantics, direct mutation and lifetime boundaries, checked metadata allocation/fallback and actual entered work. Use the existing predicate as the genuine LOCAL provider consumer, with deterministic original/fixed shallow semantics, deep work discrimination, false and late-false owners, shared and independent graphs, relevant Source/current-model negatives, meaningful mutants, strict scoped checks and independent contract/microscope passes until0defects0smells0nitpicks. Full staged first-rebuild/output composition remains required by F366 after this provider, with no reverse dependency on F366's comparator. Registration does not approve a mechanism or complete a gate. All final Source/Native/Python/Word/hash49/CI/SemVer/F286/RSS/timing riders remain pending. Never re-record baselines.

### F-X368, Close Markdown import error priority contract

**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: independent contract review and workflow metadata regression.
**Spec reference**: 04-opc-and-packaging.md Producer read and writer authority, 10-bindings-spec.md Native Word facade stability HTML/Markdown import clauses, 12-testing-strategy.md Test taxonomy, and the sole F344 design's Original-event failure priority section.

Q-S961-INT-102 owns the narrow documentation closure of F344's competing diagnostic/resource failures. F344 must retain project_markdown's whole-input guard and original per-event count, depth/retained-text and source bookkeeping order. Unsupported raw events and unmatched exact closers keep immediate diagnostic handling until an exact supported InlineHtml opening requires bounded lookahead. Pair only admitted events within the actual container/top-stack contract. Flush each fully resolved segment's definite drops in original event order before requesting a later event, then emit converted and ordinary events. No already flushed prefix is rescanned.

At the first original event-check failure inside an unresolved segment, exclude that failing event and request no suffix. Completed pairs contribute no raw diagnostics. Unsupported/mismatched events and openings already retired by a real container End are definite drops. Still-live exact openings at the hard cut remain unresolved and do not contribute a guessed diagnostic. Replay definite drops against the actual cumulative cap, returning an earlier diagnostic-cap failure if reached, otherwise the first saved original scan failure. Natural EOF retires unmatched openings and retains the original final-depth check. A resource cut is not EOF. No HTML emission or template/image work follows either failure.

Inputs with no exact supported opening preserve original diagnostic priority and early exit. Completed pairs intentionally remove old diagnostics, and a live opening at a hard cut intentionally may expose a later budget failure even when the complete input would leave that opening unmatched. The sole F344 contract states this compatibility consequence and its exact message/location and parser-premise controls. Keep existing numeric input/event/depth/text/output/diagnostic bounds, successful original byte ranges, public combined diagnostics and template atomicity. Added segment work/metadata is bounded by admitted original events, without a second parser, suffix scan, new quota or Source/Field credit. Do not promise unchanged candidate-input allocation, panic timing or universal parser runtime.

This story changes documentation only, with independent clean contract and implementation reviews plus affected metadata policy. F344 owns actual product changes, original/fixed small-limit and public combined-diagnostic assertions, all14current writer spaces through Native import/reexport and both independent judges, nine mutants and every consumer/resource/final rider. Those executions remain required and cannot be claimed by documentary closure. HLD10 product intent remains F344's work. F368 supplies no dependency-prefix exception, F344 approval or automatic completion. Never re-record the49entry baseline.

### F-X369, Close scoped Markdown break failure-priority contract

**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: independent contract review and workflow metadata regression.
**Spec reference**: 10-bindings-spec.md Native HTML/Markdown original-byte/resource and atomicity contracts, 12-testing-strategy.md discriminating semantic controls, sole F351 A4/A5 and current-provider composition, approved F344 Original-event failure priority.

Q-S961-INT-103 owns narrow documentation closure of the composed scoped-break failure-priority contract. The sole F351 plan maps A4/A5 to BRP1-BRP6. Exact admitted br inside a live F344 unresolved-emphasis segment contributes no definite raw-HTML drop, retains original event and UTF8 byte charges, and does not retire the opener. The first failing original event is excluded before conversion/drop and no suffix event is requested. Preserve the unchanged approved F344 original-event ordering, real-End/EOF versus cut distinction and cumulative definite-drop arbitration.

Required heading and table-cell discriminators include a later retained-text cut, the same admitted prefix with a closer beyond that cut, and a cut on the original br event. Qualify actual pinned-parser events/ranges/charges and independently derive table counts before any desired assertion. The proposed heading prefix em/x/br charges4+1+4 is not execution credit. Completed-pair positives and noneligible spelling/image-alt controls prevent global diagnostic suppression from passing. Record actual entered event ordinal/range and boundary where needed in existing html.rs test/loop locations, preserving exact instrumentation/restoration and production policy. No preliminary full-input classification proves early exit or pulldown internal runtime.

F351 must execute a dedicated compiled mutant marking only eligible buffered breaks as definite drops at hard-cut arbitration, with a named diagnostic-versus-retained-error kill. An ordinary break-omission mutant is insufficient. Current-event/suffix variants and every original A1-A8 remain required. No new parser, public seam, quota, Source/Field authority, broad raw admission or expected-character waiver is selected.

This documentation story requires actual independent clean contract and implementation reviews plus affected workflow metadata/prose/diff/adapters. Independent F351 fullpass1 records0defects1smell0nitpicks and affectedpass2 statically closes S1 at0defects0smells0nitpicks, with no runtime claim. F351 remains actual product/RED-GREEN/BRP/source-location/resource/atomicity/mutation owner and waits for genuine integrated F344 completion before claim. F344 retains its protected priority and runtime obligations. No LOCAL exception, done status, delivery ledger or product success follows documentary closure. Both break-aware readers and every Native/Python/CLI/Word/schema/Source/hash49/CI/SemVer/F286/fullverification/review/delivery rider remain pending.

### F-X370, Keep plain whitespace outside Markdown emphasis spans

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X337
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md Word chart text export/Markdown emphasis and current code semantics, 12-testing-strategy.md semantic export qualification, preserved F203 whitespace-only segment and F335/F337 contracts.

Q-S961-INT-104 registers independent F344 composition triage D1, report24814633. Actual current writerb6398b97 renders a physical plain-space run between a bold/italic/strike core and an italic/strike code core inside enclosing italic and del spans. The fixed F344 Native importer therefore faithfully changes the gap's direct mark bits0 to6. Exact s weighted seed335/index0 fixture is an actually written/reopened package. Actual compiler0 and child101, immutable artifact0f4560e1 and literal emitted markup distinguish a writer failure from the six-tag importer. The existing gap path discards whitespace-piece marks at markdown.rs1358-1361, keeps spans according to the next core at1399-1416 and emits the gap under them at1511. Old F335 tests/judges filter whitespace and supply no gap-mark proof.

Adopt the INT recommendation to keep plain whitespace gaps outside all enclosing emphasis/strike spans while preserving F203 edge/whitespace-only undecorated behavior, actual internal-core whitespace, F335 delimiter/flanking and physical hard boundaries, F337 code joins and special characters, hyperlinks and accepted field/control/revision owners. Use the existing render_inline gap/boundary mechanism without a new API, module, file, trait or generalized serializer. Do not erase the importer's correctly represented marks, change expected0 to6, filter whitespace or invent a new unsupported source class. Cover zero/one/many gaps, each mark and combination, code adjacency, partial mark overlap, owner breaks and imported/current source fixtures.

Require actual current-source Native writer old/fixed discrimination, focused exact-output and semantic-gap assertions, meaningful compiled mutations, strict scoped gates, HLD10 intent and independent microscope0defects0smells0nitpicks. The complete14space/both-reader/Native import-reexport and every actual whitespace expectation remain final integrated obligations, with original counts and expected characters preserved. Compose this separately labelled writer repair into F344 before qualifying its strict current-writer LOCAL gate. No gate waiver or changed F344 six-tag algorithm is selected. Final Source/Native/Python/CLI/WASM/Word/schema/hash49/CI/three-hostSemVer/F286/fullverification/review/delivery remain due. Baseline49 is immutable, any actual output delta is separately declared and reviewed, never re-recorded.

The VT aggregate failure is separately classified as the existing XML1.0 target refusal, not another defect. Preserve all22800original writer rows, the actual22200completed non-whitespace import comparisons and failed chunk. Static counts leave60package-origin and90VT-free appended rows unqualified, plus450original-VT candidates requiring actual-written/projected per-row classification. A family label alone authorizes no skip, refusal or success. Existing InvalidXmlCharacter11 is asserted only where that actual forbidden code point reaches the Word output. No replacement character, weakened XML admission or blanket540row waiver is selected. F344 owns the remaining importer corpus execution and its unchanged resource/atomicity obligations.

### F-X371, Preserve bookmark registry membership during TOC ID permutations

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X343
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md Native TOC rebuild, deterministic marker allocation and live/save behavior, 12-testing-strategy.md causal semantic discrimination and Source/resource qualification.

Actual authentic predecessor07841600 public control9 compiles0 and fails101 after admitted ordinary headings and two independently bounded TOCs requesting reverse physical heading order. First rebuild reports2entries,2newtargets,0diagnostics and first save succeeds with exact title/style/anchor/PAGEREF/page premises. One unchanged LIVE rebuild then refuses ambiguous duplicate bookmarks at frozen regression_test.rs:423309. No second save or downstream stability result is claimed. Complete389member manifest8c352378 and executed artifactab6f962e preserve the exact producer, public sequence and waited outcome. Failed control8 compiler101 remains separately retained, and all358PI7inputs were restored after both attempts.

Earlier qualified PI7 causal observations separately show simultaneous model remap1to2/2to1 but sequential registry removal/insertion loses membership. Current Native document.rs:28030-28102 has the exact same canonicalize_toc_bookmark_ids function as the authentic predecessor, including the destructive per-entry registry loop at28079-28100. The public error has several inspect return sites, so the uninstrumented control does not identify its exact internal refusal site. This is outside F359 fragment selection/reuse and requires its own current-source RED and causal/fixed proof. Register F371 in S96.1 and adopt collision-safe simultaneous registry remapping, preserving actual names, marker pairs, role membership, public save/rebuild, allocation/exhaustion, Source budgets and staged atomicity. Do not replace live acceptance with reopen, erase targets/PAGEREF, force page values or change F359 known67 under this story.

Normal design must audit the actual three identifier sets and all canonicalization callers, qualify permutations/chains/identity/empty/mixed imported and authored owners, preserve unrelated role members and existing error order, and choose the smallest existing-file repair. Require current Base RED/fixed GREEN, independent contract and implementation review, meaningful compiled mutants, exact source restoration and strict scoped gates. All full Native/Source/resource/Python/CLI/Word/schema/hash49/CI/SemVer/F286/final verification/review/delivery remain pending. No Source repair, approval, claim, LOCAL exception, ledger, baseline repin, push or tag follows intake.

### F-X372, Align template callback aggregate expectations with original owners

**Sprint**: S96.1
**Size**: S
**Depends on**: F-X365
**Test gate**: regression
**Spec reference**: 10-bindings-spec.md Native original template formatter location contract, approved F365 original/public mapping and copied-part inheritance, 12-testing-strategy.md full original callback identity and complete consumer vectors.

Actual current-prefix F338tests2check0/build0 executes both unchanged canonical integration aggregates through normal artifacta12bd731. The126row test fails on3rows and the70row test on7rows, solely in callback calls-vector part names. Existing expectations at crates/rdocx/tests/integration_test.rs:36136-36267 and37337-37418 name copied header/footer parts. Actual callbacks name original header1.xml/footer1.xml, as approved F365plan74-84 requires. Root independently removes only the parsed calls vector and verifies every changed row is otherwise byte-identical, including output, references, markers, copied package parts, identities, graph, kind/path/occurrence and counts. The complete441member packet089c7ce1 and full vectors09d9bf6c remain immutable. Source7and seven current F365selectors actually pass separately. No aggregate is relabelled GREEN.

Register a separate S96.1test-maintenance story after completed F365, under the standing ruling to fix every finding and adopt INT recommendations. Align ONLY the50callback part-name entries within the10affected literal expected rows with independently qualified original public locations. Preserve all196rows, entire inputs, equality assertions, order/count/path/occurrence, complete output/package/reference expectations and every refusal. Do not normalize copied parts away during comparison, copy arbitrary observed output as an oracle or change production behavior to satisfy stale expectations. Keep raw first-copy names and copied relationship targets distinct from the original callback owner. Actual Base failures remain historical and must be followed by independently reviewed current expected-value proof and full aggregate GREEN.

Require normal design/approval/claim/implementation/microscope and scoped metadata gates. A proposed genuine LOCAL provider checkpoint must actually pass both complete aggregates plus applicable original-location/Source/UNCcontrols on its integrated ancestor before F338claim. No public API, product source, formatter policy, Source credit, error/admission, output graph, namespace or hash49baseline change. F338retains its independent28intended-success refusals, B12refusal-message distinction,3bodyDrawingML and2shifted callback failures, current source mapping/B15/X2and all own acceptance. Final Native/binding/Word/Source/resource/CI/SemVer/F286/fullverification/review/delivery remain due. Registration is not approval, source grant, LOCAL or final acceptance.

### F-X373, Persist compatibility child leases before observation and qualify graceful cleanup

**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression
**Spec reference**: 15-build-and-toolchain.md CI job matrix finite process execution, .claude/commands/verify.md Build/artifact/semantic outcome, standing S96.1 primary receipt, ownership, wait and TERM20 constraints.

Q-S961-INT-107 records the existing scripts/sprint_workflow.py compatibility_process supervision defect. Current source90de54ac publishes its primary PID lease only after fallible ps observation at4683-4685, then unconditionally attempts group signals at4698-4707 even after observation failure or an already completed wait. A controlled probe invokes the real current function with mocked Popen/ps/signals: before denied observation no lease exists, cleanup requests TERM and KILL without observed identity, and the final lease still lacks PID/identity. No real child or signal is used by that probe and no wrong-target incident is claimed. A second actual calling-thread observation sees SIGTERM added to the mask at the mocked spawn boundary, then restored in the parent. The child inheritance consequence still requires an actual controlled-child regression.

Adopt the INT recommendation to publish secure primary Popen PID/argv/cwd launch facts before any fallible observer, keep requested group distinct from observed identity, preserve the original caller signal state without adding blocked SIGTERM to the child, and defer parent interruption across the spawn-to-receipt interval without leaking a signal mask. Require fresh exact PID/UID/PGID/start proof before TERM, never signal an already reaped leader, wait at most20seconds after qualified TERM and never send KILL. Unknown identity, surviving descendants or missing actual wait retain an explicit unsafe/unreleased lease and cannot become acceptance. Preserve first errors, existing result/report keys, source/artifact/semantic distinctions and final CI routing. No environment dump or unrelated process/group cleanup.

Use existing sprint_workflow.py and test_sprint_workflow.py only, with controlled fake-process fault cases plus actual owned successful/timeout children, signal-mask/sentinel and finally-wait proof. Extend existing policy test methods with bounded subcases so the mandated256tests/2skips remains explicit. Require normal design/approval/claim, actual old/fixed discrimination, independent contract/implementation passes until0defects0smells0nitpicks and scoped policy/prose/adapters gates. HLD15 CI finite-process supervision is the mechanism owner. No Source/Field/API/allowance/font/layout/hash49baseline change, no remote execution or hosted CI acceptance. Only the original final Q36push/dispatch remains permitted. Registration supplies no Source grant, approval, completion or tag.

F-X373 also owns Q-S961-INT-108 and Q-S961-INT-109. Honor every parent TERM captured during final persistence before returning after handler restoration. Keep initial identity-observer timeout as the original observer error, distinct from the actual case-wait timeout. Preserve first-error identity, actual waits, retained unsafe leases and the existing caller/report contract. These are same-owner acceptance clarifications, with no new feature dependency or API.


### F-X374, Preserve companion ownership in Native document insertion

**Sprint**: S96.1
**Size**: L
**Depends on**: F-X378, F-X380
**Test gate**: regression
**Spec reference**: 03-architecture.md fragment ownership and Native insertion, 04-opc-and-packaging.md companion dependencies and relationship ownership, 10-bindings-spec.md Native insertion and held handles, 12-testing-strategy.md complete consumer and refusal evidence.

Q-S961-INT-110 registers the uncovered Native import finding disclosed by PR448 at77c101edd5a8394daf9a993aaa0154285cdb7e4d. Current source-supported evidence is document.rs51852-51881 and51926-51937 plus field.rs5982-5999,6165-6168 and6858-6866. Native insert_document selects native_body_only and skips comment/note companion closure while keeping body references. append and append_with_break clone body content through their shared helper and reserve styles/numbering only. Comment ownership rejects markers without their owned definitions. This is static dataflow evidence, not a current executed RED. F287 owns comparison note custody and does not cover these three import consumers.

Adopt supported selected-body dependency closure through the existing authenticated fragment importer rather than silently dropping source markers or manufacturing ownership. Preserve comment root/reply metadata, supported imported marker cardinalities, foot/endnote identities/text, owning-part relationships, unknown XML, existing destination owners and collision-safe remapping. Selecting body content must not append unrelated stories. Audit every body-reference publisher, styles/numbering policy, nested cell/textbox payload and all three Native entry points. Existing public signatures are infallible and use internal preflight expect boundaries. Design must name exact API/error/atomicity consequences and any actual in-sprint provider before approval, without silently changing a signature or publishing partial data. Coordinate F316/F318/F319 shared importer work and F292 graph policy without assuming those stories repaired these consumers.

Require actual original/fixed Native cases with single/root/reply comments and ordinary notes, destination collisions, malformed or unsupported closure, source and destination held-state checks, exact package graph and save/reopen. Keep plain-body insertion and unaffected styles/numbering controls. Refusals must retain old mandatory priority and publish nothing. Use existing modules/test entrypoints, normal design/claim/independent microscope/scoped gates, HLD intent and final schema/Word/binding/hash49/resource/CI/SemVer/F286 union. Registration grants no Source, completion or native compatibility.

F-X378 owns the newly confirmed existing shared-importer selected-story companion discovery/remap defect. Its approved contract and genuine completed provider checkpoint must precede F374 implementation. F374 retains its Native caller/style/imported-cardinality decisions and does not repair the shared producer implicitly.


F374 also consumes F380's real selected-header/footer style/list dependency and final-map publisher. F380 must have an explicitly approved genuine LOCAL provider gate actually passed, clean implementation review and integrated source ancestor before F374 claim. Native caller style policy and its intentional selected-modern refusal remain F374, with no F381 edge.

### F-X375, Preserve row boundary XML through span and omission edits

**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: 03-architecture.md table mutation ownership, 04-opc-and-packaging.md preserved raw XML, 10-bindings-spec.md Word table edits and schema sequence, 12-testing-strategy.md structural and atomicity controls.

Q-S961-INT-111 registers PR448's independently uncovered row-boundary loss. Current Native table.rs2213-2237 and2324-2330 remove/insert/pop/push cells directly. Preserved row XML is indexed at direct-cell boundaries and emitted by lower table.rs217-225 and3257-3275. A terminal marker beyond the reduced cell count is omitted, and leading edits can move a range boundary onto another cell. Existing Native marker-aware helpers at1207-1227 establish a concrete policy owner. These are static source proofs, not executed failures.

Adopt marker-aware removal and explicit before/after-boundary insertion semantics for span growth/narrowing and leading/trailing omission consumption/restoration. Preserve every qualified bookmark/permission marker, lexical raw payload, pairing, physical cell association and schema order, including terminal and empty boundaries. Audit all callers and equivalent raw vector publishers. Keep F293's approved finite span admission and strict omission/numbering/opaque refusals. This story does not adopt the donor's broader consumption rules or add a new API/validator/module.

Require actual Base/fixed marker and retained-cell discriminators, both directions and round trips, zero/one/many markers, nested payload and incompatible/atomic controls through Native and existing Python surfaces. HLD intent, independent clean review, meaningful compiled mutations and scoped gates precede integration. Full schema/application/binding/resource/hash49/CI/SemVer/F286 and sprint gates remain pending. Existing boundary helper availability is not new implementation evidence.

### F-X376, Keep semantic paragraph properties when merging table cells

**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: 03-architecture.md table content and revision ownership, 04-opc-and-packaging.md preserved XML, 10-bindings-spec.md merge and section-owning paragraph contracts, 12-testing-strategy.md semantic preservation and refusal.

Q-S961-INT-112 registers PR448's merge data-loss finding. Native table.rs678-685 removes all paragraph properties before lone-empty equivalence. merge_cells at1550-1564 can then omit a selected paragraph when other selected content is substantive or when a non-origin paragraph appears empty. Tracked paragraph marks, property/numbering changes, section state and visible numbering can reside in those discarded properties. F293 explicitly freezes old merge behavior. This new owner preserves the distinct defect rather than claiming it was already repaired. No current runtime reproduction is supplied by registration.

Adopt a content-aware merge decision that retains paragraphs carrying revision, section or visible numbering state, preserves unknown/opaque metadata and refuses unsupported ownership before publication. Cover origin/non-origin and all-empty merges, across/down orientations, held values, saved/reopened structure and Native versus actual Python section-owner refusal. Preserve the approved ordinary-formatting-only domain and existing vertical-merge/hMerge/opaque guards. Do not silently consume a visible list number, widen span/omission admission, or replace operation-specific ownership rules with an unsupported universal classifier.

Design must pin exact modeled/raw property and effective-numbering decisions, shared callers, first errors and schema placement, with discriminating actual Base/fixed assertions and meaningful mutations. Use existing files/test binaries, independent contract and implementation closure, strict scoped gates and current HLD intent. Full Word/schema/binding/Source/resource/hash49/CI/SemVer/F286/final acceptance remains pending. No Source, API, provider completion or baseline change follows intake.

### F-X377, Qualify read-only process snapshots without setuid ownership assumptions

**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression
**Spec reference**: 15-build-and-toolchain.md finite process ownership, .claude/WORKFLOW.md actual execution evidence, .claude/commands/verify.md build/artifact/semantic boundaries.

Q-S961-INT-113 registers a controller protocol error exposed by both restart diagnostic batches. Each completed its workload primaries, then launched /bin/ps as a compatibility_process primary. Its effective-UID check refused ownership, preserving failed collection and an unsafe supplemental lease. The helper's strict signal guard is correct and must not be relaxed. Actual read-only observation PS-SELF-UID-OBSERVATION.json records launcher real/effective501 and the spawned ps self-row effective0/real501, with actual launch receipt, wait0 and no signals. /bin/ps is root-owned setuid. The original failed leases did not retain a mismatching tuple, so do not invent an original tuple or a fast-exit race.

Adopt an explicit read-only observation protocol distinct from identity-enforced workload supervision. Fixed observer argv/cwd/executable, actual primary receipt before fallible work, checked bounded/finally wait, output/error and actual privilege distinction must remain reviewable. A setuid read-only observer receives no signal authority and cannot impersonate an ordinary same-UID workload. Keep all workload UID/PID/PPID/PGID/start checks, fresh qualified TERM20 only, no KILL, original failures and target-idle/lock/cleanup evidence. Select the smallest existing workflow/documentation/test change, with no new shipping module/file/API or environment dump. Independent design must choose the exact observer mechanism before implementation.

Require controlled observation and failure/persistence/wait cases plus actual owned read-only evidence and source-restoration proof. Extend existing policy test methods so the mandated256tests/2skips remains explicit. Update canonical guidance/adapters when needed, run prose/drift and affected metadata policy, and obtain independent clean contract/implementation review. Compatibility helper4c and existing frozen controller evidence remain historical and must not be repinned to conceal failures. No product/source-credit, hosted execution, push or final acceptance follows this registration.


## F377 contract launch-order amendment, Q-S961-INT-114

Independent contract pass1 D1 belongs to the existing F-X377 observer lifecycle. Adopt its recommendation under the standing INT ruling: install parent TERM deferral and enter the actual finally-wait scope before Popen, retain the returned child and PID before honoring a stop, and attempt launch persistence before draining that stop. Preserve the earlier persistence error, unblocked child TERM and no-signal policy. Controlled Popen-return and first-persistence callbacks must prove the ordering. Revised contract pass2 reports0defects/0smells/0nitpicks. This is a same-owner acceptance amendment, following F373 Q108/Q109, with no new product F-ID or dependency cycle. Plan approval supplies no implementation or observer acceptance.


## F348 copied-companion regression amendment, Q-S961-INT-115

Independent implementation microscope pass1 finds1defect/0smells/0nitpicks. D1 belongs to F-X348's existing approved copied-note/comment consumer contract. The executed Text-only rich fixtures keep shared companions and do not prove the actual copied companion relationship/identity paths. Preserve those genuine shared controls, all four GREEN functions and twenty qualified public legs. Adopt a bounded public rich DOCX-fragment discriminator that actually copies both notes and comments, renames a same-spelled local bookmark/reference and preserves the qualified relationship anchor through each actual owner table, payload and save/reopen. Record actual old-product RED and fixed GREEN, with setup/refusal failures kept distinct. Use the existing test carrier, preserve all old assertions and product logic, and require independent microscope pass2 after remediation. This is a same-owner regression-acceptance amendment, with no new product F-ID or dependency cycle. The unexecuted mutation controller stays frozen and ungranted until this local gap closes. Full original final gates remain pending.


### F-X378, Remap note and comment references in copied fragment stories

**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: 03-architecture.md selected fragment ownership, 04-opc-and-packaging.md companion and relationship closure, 10-bindings-spec.md import_fragment and Python insertion closure, 12-testing-strategy.md complete consumer and source-bound regression evidence.

Q-S961-INT-116 registers the current shared-importer dataflow defect exposed by independent F374 contract pass1 and a separate read-only applicability trace. Existing HLD10:1840-1847 promises import_fragment note/comment/reachable companion closure and conflicting identity remap. HLD10:5203 promises complete Python insertion closure. General import_fragment at document.rs40776 reaches field.rs5615/5843. Python document.rs14491-14520 selects General for_insert_document. Rich field.rs5595 uses the same importer with its separate external=false policy. A full-shape body root and its full-shape reply in an already selected internal section header/footer are not excluded by the partial-count guard at field.rs15964-15997. Body root selection at5981-6000 and comments.rs2472-2517 includes the descendant definition.

Copied header/footer stories are patched at field.rs6817-6838 before import_fragment_comments_staged at6858-6866 allocates fresh definition IDs. Final comment_remap patches main6872/6905 and notes6881-6889, not copied_stories. allocate_copied_story7696 and identity allocation15179-15229 do not provide that later comment map. Marker-family freshening8239/8310 excludes comment atoms. Existing note/comment dependency discovery6165-6177/8164 also lacks an explicit inventory of separately copied selected header/footer source XML. These are current static source facts. No actual public return, panic, admission or RED has been executed for this finding.

Adopt one complete selected-owner discovery and final reference-map flow through the existing importer. Discover required note/comment dependencies from the actual selected body and every already selected copied story, preserve source StoryId and part-local relationship authority, and apply final owned comment and applicable note maps to each actual transported owner. Handle recursive selected companion dependencies with the existing closure machinery rather than another copier or global rId lookup. Preserve existing General/Python full-shape admission and partial-count refusals, rich external prohibition, source-order and opaque payload, caller-specific policy, allocation/error priority, staged publication and held-state behavior. Do not import unrelated stories or silently substitute a validator refusal for a supported valid transport. Native-only accepted imported cardinalities and legacy append style remain F374, which depends on this provider.

Design actual full-shape body root plus selected header and footer reply cases with colliding destination IDs, distinct source/destination owners and unrelated destination stories. Include note references introduced only by an already selected story, transitive and repeated references, own relationship targets, unsupported and late-refusal controls. Require current Base admission and first-cause characterization, fixed graph/physical-marker equality, save/reopen and unchanged source/destination state through public General, actual Python and supported internal rich routes. No narrowed marker policy, new API/module/binary, new credit or unproved public success. Normal approved design, claim, source-bound RED/GREEN, meaningful compiled mutations, independent clean contract/microscope and scoped HLD gates apply. Any genuine LOCAL provider exception must be explicitly approved and actually pass on the integrated ancestor before F374 starts. Full schema/Word/binding/Source/resource/hash49/CI/SemVer/F286/final union remains pending. Registration supplies no Source, dependency completion, baseline repin, push or tag.


### F-X379, Preserve inherited numbering when consuming grid-edit cells

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X376
**Test gate**: regression
**Spec reference**: 03-architecture.md table mutation ownership and semantic content, 04-opc-and-packaging.md table consuming edits and refusal, 08-rendering-spec.md inherited paragraph and table-style numbering, 10-bindings-spec.md existing span/omission APIs, 12-testing-strategy.md semantic preservation and source-bound evidence.

Q-S961-INT-117 registers a pre-existing semantic-content loss found while closing F376's default-numbering design. table.rs1012-1021 admits a lone CT_P::new with no direct properties in both span and strict omission modes. Width-only cell metadata passes1022-1036. Destructive callers are span2306/2324, leading omission2208/2213 and trailing2226/2231. Current Table has no document style context at1339. Renderer style_resolver486-523 includes docDefaults, table properties and default paragraph chains even with absent direct style/properties. engine12533-12561 forms effective numbering,12665-12667 generates a marker without a nonempty-run/text condition, and12748/12764 emits it before run conversion12898/13010. Table base/conditional/default styles also reach that path through table675/1738-1751/2162-2166/2228-2239. This is source-supported content loss, not an executed RED.

A valid two-column row can have an ordinary Total origin with direct numId0 and an adjacent width-only empty paragraph inheriting a positive decimal list from docDefaults/default Normal or table style. The adjacent paragraph renders a number, but span growth deletes it. Empty leading/trailing edge cells have the same omission defect. F293's finite ordinary-property widening did not cause the pPrNone case and deliberately froze strict omissions. Its A4 semantic safety debt and F375's unchanged classifier constraint need this separate home, without relabelling their historical local results.

Adopt context-aware refusal at all three existing destructive boundaries, using the actual current immutable style/settings context that F376 must first provide through real Document, related-story and nested Table/Row/Cell handles. Recompute current paragraph/table facts at the operation, never cache a creation-time Boolean. Retain F293's finite direct formatting domain, strict formatted-omission refusal, current malformed/opaque/revision/section guards, width arithmetic, first errors, candidate atomicity and F375 boundary rebasing. Do not reuse merge's consumption policy wholesale or admit new cell content. Direct, default, inherited, conditional, missing/ambiguous and cancellation states require explicit conservative policy and independently qualified positive controls. No new public API, renderer, generic style framework or resource allowance is implied.

Require an approved F376 provider contract and actual genuine completed local context checkpoint on the consumer Base before implementation. Design must pin actual existing Native span/omission and Python span signatures, source/handle context, current empty-paragraph marker emission and exact context classification. Qualify current Base visible-content discrimination plus fixed atomic refusal for span and both omissions, same ordinary unnumbered positives, current/default/table-style changes and nested/related owner selection. Python has no omission setter, so use actual span calls and Native-output read/resave rather than inventing one. Use existing test carriers and literal expected marker/paragraph states, actual selected render/positioned marker evidence where promised, semantic mutants, independent clean contract/microscope, source restoration and scoped HLD gates. All Source/resource/performance, schema/Word, installed bindings, immutable49hash, CI/SemVer/F286/final gates remain. No Source, approval, provider completion, baseline repin, push or tag follows registration.


### F-X380, Keep selected fragment story styles and numbering owned

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X378
**Test gate**: regression
**Spec reference**: 03-architecture.md selected fragment ownership, 04-opc-and-packaging.md rich/selected-story style and numbering maps, 10-bindings-spec.md General/Python/rich fragment consumers, 12-testing-strategy.md semantic and source-bound qualification.

Q-S961-INT-118 registers the separate current selected-header/footer-only style and numbering loss found during F378 fact closure. HLD04:2213-2215 explicitly promises reachable styles and numbering deterministic collision maps for the selected-header rich fragment flow. F316 plan:233/A3/A4 promises each record's fragment styles/numbering resolve to its own content. General HLD10:1840-1847 and Python:5203 also promise the selected closure. F318 bookmark/annotation identity and F319 region companion references do not repair implicit style/num dependencies. No completed provider or historical outcome is reopened or relabelled.

Current field.rs7138-7170 prunes from main plus note/comment companion XML, without selected header/footer XML, and7225-7241 discards their otherwise unreferenced style and numbering definitions. remap_fragment_style_collisions7460-7581 patches main, notes and comments, not selected header/footer style references. Final numbering_values6980 likewise excludes copied_stories. Their patch loop6817-6838 supplies other identity maps, not pStyle/rStyle/tblStyle/numId maps. A plain internal section paragraph can select a header whose only payload uses nondefault source style H or valid source numId7, with no notes/comments or malformed/external/opaque edge. Missing or conflicting destination H/7 then exposes the absent dependency/map. These are source/contract facts, not an actual executed admission, RED, output or rendered result.

Adopt complete explicit selected-owner style/numbering dependency selection and actual final-map application through the existing importer mechanisms. Preserve owning source part, actual policy, selected basedOn/link/numbering dependencies, equivalent reuse versus rename distinctions and deterministic allocation. Apply final references to actual copied selected owners while preserving each owner's relationship and bookmark policy. An equivalent destination part whose bytes need a final-map change must not be mutated behind existing users or reused as unchanged. Use existing selected closure and maps, not a second copier, global rId lookup, general styles framework or source-default font materialization. Do not widen conditional style rendering, raw XML grammar, rich external acceptance or Native body-font contracts. Coordinate F378's actual source-owner roster and newly discovered note/comment dependencies, selecting a formal provider edge only when its concrete approved interface is actually required. Shared-file overlap alone is scheduling, not completion evidence.

Design current Base witnesses with selected header and footer style/numbering references absent from main/notes/comments, absent/equivalent/conflicting destination definitions, repeated records and internal fragment routes. Compare actual resolved style/list semantics, exact physical references and saved/reopened graph, source and unrelated destination owners, alias/foreign lookalikes and opaque-renamed-target refusals. Inventory Generic/Python/rich/region/template repeat consumers and both actual Source branches, retaining source_owned_numbering, old mandatory first errors, publication atomicity and original Source/resource rules. Required modern/opaque decisions remain explicit factual work, with no invented preservation result. Use existing carriers, actual old/fixed discrimination, semantic source-restored mutants, independent clean contract/microscope and scoped HLD gates. Full installed/typing/schema/Word/rendering/Source/performance/resource/hash49/CI/SemVer/F286/final union remains due. Registration grants no Source, approval, provider completion, baseline repin, push or tag.


Design selects the concrete F378 selected-owner roster carrying actual source StoryId, part and XML before dependency pruning. F380 consumes that real provider rather than discovering headers again or inferring owners from copied destination parts. This establishes F380 to F378 as a formal completion edge under Q118. F378 must explicitly qualify these physical roster facts in its approved genuine LOCAL gate and integrate as the consumer Base ancestor before claim. Draft descriptions and shared-file scheduling do not qualify the dependency.


## Diagnostic outer first-error amendment, Q-S961-INT-119

Actual independent F362 canonical controller pass1 finds1defect/0smells/0nitpicks in its unexecuted9ced proposal. Fallible outer finally lease decoding, hashing or receipt persistence can replace the captured first supervisor exception and prevent its receipt. Root's full read confirms the same unexecuted sibling F348 Base4/Green2 f44 pattern. Adopt separate successor corrections for these existing F362/F348 controller acceptance obligations: retain the exact first exception or actual primary result, collect later observation/persistence failures in ordered supplemental records, attempt durable receipts without requiring every observer to succeed, and keep any such failure disqualifying. Preserve both original proposals, source/helper4c, signal authority, profiles, raw outcomes and all pending gates. No runtime failure or product defect is inferred. This is a same-owner private-controller acceptance amendment with no new product F-ID, framework, API or dependency. Actual independent clean F362 pass2 and Root fullread/authentication/grants remain required.


### F-X381, Preserve selected modern comment metadata during fragment import

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X378
**Test gate**: regression
**Spec reference**: 03-architecture.md physical comment ownership, 04-opc-and-packaging.md selective owned modern metadata and opaque payload, 10-bindings-spec.md fragment companion closure and modern comment ownership, 12-testing-strategy.md source-bound native and binding qualification.

Q-S961-INT-120 registers current source-supported silent omission of selected modern comment metadata through existing General/Python/internal rich fragment transport. Document::from_opened_package at document.rs30328-30360 models comments and commentsExtended while retaining modern parts in the package. Fragment::from_range at field.rs1624-1712 retains that package and selected body. Selection at5984-6000 and full-shape guard15964-15997 supply no modern preflight. comments.rs1186-1204 supplies selected comments XML only. field.rs6105-6162 scans explicit relationships within it, not the implicit main-owner commentsIds/commentsExtensible relationships. Part closure8785 follows seeded edges only. comments.rs1207-1299 allocates fresh comment and paragraph IDs and copies comments/Extended, with no modern entry transport or refusal. ensure_comment_models2346 and relationships2371 provide those two parts only. Later field.rs6858-6909 cannot restore the missing modern graph.

An entirely internal full111 body root with a real comment paragraph ID, a main-owner relationship-resolved commentsIds entry mapping that paragraph to a valid eight-hex durable ID and a matching commentsExtensible entry is the bounded witness. Existing regression_test.rs63481-63563 constructs relocated /annotations/ids.xml and extensible.xml and calls open/validate ownership, but this intake did not execute it or the import. HLD10:1840-1849 and5203 promise General/Python companion closure. The current ownership reader at comments.rs4242-4333 recognizes modern paragraph/durable ownership, and HLD04:1190-1197 requires selective owned modern rows and preserved unknown payload. F292 movement, F318 identity and F319 region references do not repair cross-document selected modern transport. F374's proposed Native refusal is not an approved General policy.

Adopt complete selected modern metadata ownership through existing importer and modern-part mechanisms. Pin exact comment, paragraph, parent and durable-ID maps and actual source/destination relationship authority, including relocated parts and deterministic collisions. Preserve selected modeled and unknown payload, source order where contracted and unrelated destination entries and physical owners. Resolve concrete supported versus unsupported modern source facts before approval, with conservative atomic refusal for an unproved supported rewrite rather than silent metadata loss. Do not introduce an arbitrary schema framework, globally refuse all modern metadata, broaden rich external policy or change completed movement/cardinality contracts. Coordinate F378/F380 owner selection through actual approved interfaces, without inventing a formal dependency from shared-file overlap.

Design current Base public admission and exact first-cause discrimination before qualifying RED. Cover General, actual installed Python insertion, internal rich and actual region/template consumers, zero/one/many selected threads, colliding and noncolliding durable/paragraph IDs, relocated and equivalent/conflicting destination parts, same literal rIds in distinct owners, save/reopen and held/source/unrelated state. Include opaque selected attributes/children, namespace aliases, malformed or ambiguous ownership and late-publication refusal controls with exact current error priority. Use existing test carriers, source-restored meaningful mutants, independent clean design and microscope, scoped HLD gates and explicit final riders. All Source/resource/performance, schema/Word, installed typing/bindings, immutable49hash, CI/SemVer/F286 and final integrated gates remain due. Registration supplies no Source, approval, runtime acceptance, baseline repin, push or tag.


Design selects the actual F378 selected-comment roster and single allocator-produced comment/paragraph remap result as a concrete provider. F381 depends on F378 completed LOCAL/integrated ancestor, with no F380 edge. Preserve the exact original ordinary paragraph-map spelling/content/lookup and allocation prefix. Modern case-qualified views and ambiguity policy belong to F381, and implicit modern relationships resolve from the real main owner separately from the comments-definition part. No map regeneration or guessed source authority.


## Imported property-source contract amendment, Q-S961-INT-121

Independent F376 contract pass1 reports1defect/0smells/0nitpicks. Typed pPr finiteness does not prove that imported docDefaults, default paragraph/base-chain or table/conditional property source lacks opaque root or modeled-child attributes. Adopt D1 within existing F376 A4/A5 and LOCAL context acceptance: choose a bounded authoritative selected-source/current-projection rule from existing modeled_xml, source_xml and raw_xml carriers before approval. Distinguish same-typed clean and opaque sources, retain when proof is unavailable, preserve ordinary same-source positives and evaluate actual typed edits after import. Specify selected physical occurrences and namespace-only wrappers. No general XML interpreter, F293 policy change, new product F-ID, implementation result or provider completion follows this same-owner amendment. F379 remains blocked on the actual approved and completed F376 LOCAL provider.


## Diagnostic inner first-error amendment, Q-S961-INT-122

F348 successor preparation exposed the retained stage() lifecycle at base4-green2-controller-proposal2/controller.py:399-401. After capturing the original helper exception, unguarded log/lease hashing can replace it. A later SUMMARY persistence error also lacks a supplemental record when an earlier error exists. Root inspected and adopts a separate metadata successor correction within existing F348 diagnostic acceptance: independently bound each fallible post-stage observation and summary persistence, retain the exact original exception/result, append later failures in order and keep every such failure disqualifying. Preserve the binding-only Base5 proposal and prior actual runtime unchanged. The actual Base4 attempt had no injected hash/persistence fault, so its setup-failure outcome is not relabelled or invalidated. Require exact-diff review/authentication and bounded controlled failure cases before a new real execution grant. No product defect, Source change, new F-ID, framework, helper change, status transition, runtime acceptance or dependency completion follows this same-owner amendment.


## Provider-readiness metadata amendment, Q-S961-INT-123

Independent F379 contract pass1 reports0defects/1smell/0nitpicks. Adopt S1: reconcile its Q121 row to the actual independently clean and approved F376 contract, retaining actual completed LOCAL/integrated source as the claim barrier. This same-owner metadata correction changes no F379 mechanism, Source, acceptance threshold, provider completion or final gate. Require independent pass2 before approval.


## Selected story allocation-prefix amendment, Q-S961-INT-124

Independent F380 contract pass1 reports1defect/0smells/0nitpicks. Adopt D1 within existing F380: initial union seeding can reserve a header-only AMerge1 and move the old body A conflict from AMerge1 to AMerge2, while interleaved new numbering definitions can consume old IDs first. Choose a concrete existing-helper prefix/suffix sequence that retains actual old closure, allocations, maps and source results, then allocates genuinely new selected-owner dependencies against completed results. Join maps without replay, cascading replacements or transitive dependency loss. Add literal AMerge1 and interleaved abstract/instance predicates within the existing24rows. Actual Base/fixed proof remains unexecuted and independent revised contract review is required. This same-owner contract amendment changes no product Source or completed result.

F374's concrete Native selected-story semantic contract also consumes F380's actual style/list publisher, so adopt F374 to F380 alongside F378 under Q110/Q118. F380's approved genuine LOCAL must actually pass the Native24row aggregate, same-input installed Python, relevant old-map/reuse/first-error controls, meaningful restored mutants, scoped/HLD and clean independent implementation review, followed by integration as the consumer Base ancestor. The full final risk/oracle ledger remains pending. No provider completion follows draft/review metadata.


### F-X382, Preserve namespace context through copied comment serialization

**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: 03-architecture.md physical Source/owner lifetime, 04-opc-and-packaging.md preserved unmodelled XML and qualified relationships, 10-bindings-spec.md fragment companion closure/publication, 12-testing-strategy.md source-bound raw/schema/application qualification.

Q-S961-INT-125 adopts independent F348 copied-fixture escalation D1 as a separate existing ordinary comment-transport defect. Native comments.rs1252/1261 clones only selected CT_Comment entries, while the fresh host is CT_Comments::new at2348. Lower comments.rs35/93 retains part-root attributes separately. The temporary per-comment CT_Comments::new serialization at field.rs6996-7000 in canonical source and the frozen F348 fixed source, also loses that enclosing context, even with an empty numbering map. The lower comments writer253-266 emits w and optional w14 plus its own root attributes. Publication hyperlink output at lower text.rs30020-30029 and safe_hyperlink_name30142-30150 can emit preferred r without a declaration when no hyperlink-local binding exists. Reparse recognizes Relationship ids only from actual bound namespaces at29690/29712-29725. These source compositions are independently cited in .claude/reviews/F-X348-copied-fixture-escalation-pass-1.md, not a new executed canonical reproduction.

The existing valid source fixture has a part-root xmlns:r and qualified r:id, proven in donor and normalized saved donor. Actual Base5 session37826 reached only saved copied-note observation, then copied-comment qualified-ID assertion failed after the expected labels/order passed. Root independently authenticated12801checks7882460754bytes0errors and allfive inner plusouter clean waits, with fixed138b8 restored. No saved comment XML was retained. Do not assert observed literal r:id removal, unbound spelling or exact intermediate byte chain. Base4 and Base5 remain unqualified copied-anchor attempts, not a namespace fix or full F348 RED.

Adopt actual namespace closure along selected comment-entry transfer and every temporary/final serialization boundary. Resolve actual source root, comment/paragraph/hyperlink local declarations, aliases, shadowing and unknown retained payload without assigning lexical prefixes semantic authority. Preserve own relationship IDs/type/mode/targets, actual source/destination owners, child order/multiplicity and unmodelled attributes/subtrees. A blanket r declaration or copying arbitrary part-root semantic attributes onto an entry does not establish that policy. Reuse existing concrete namespace/source mechanisms without a new schema framework, public API, generic or shipping module/file. Preserve current ordinary comment/thread cardinalities, first errors, staged atomicity and Source/read/write/resource rules. F378 roster/maps, F380 styles and F381 modern rows remain separate, with concrete provider overlap/dependencies determined by design rather than shared-file inference.

Require an actual minimal valid root-only predecessor discriminator and fixed qualification through existing General/Python/internal rich and real template/copier consumers. Retain generated source, intermediate where promised, saved and reopened XML bytes, expanded-namespace model fields and owner-local relationship lookup/targets. Pair inherited root binding with a locally closed positive, alias/rebound-prefix and foreign-lookalike controls, opaque selected/unrelated payload, existing populated destination scopes and empty/no-op/error/late-refusal state. Inventory all temporary serializers that can publish or reparse the copied comment, including empty versus nonempty numbering maps. Use existing test carriers, meaningful source-restored mutants, independent clean contract/microscope and scoped HLD gates. Actual SDK/Word, installed typing/runtime, Source/resource/performance, immutable49hash, CI/SemVer/F286 and full final union remain pending. Registration grants no Source change, approval, runtime acceptance, dependency completion, push or tag.


## Copied comment namespace intake, Q-S961-INT-125

Actual independent F348 two-attempt escalation reports1defect/0smells/0nitpicks: ordinary comment-entry transfer and temporary serialization can lose the source part-root namespace context. Register separate F-X382 pending/M. Base5 actually proves a copied comment relationship-labelled hyperlink has no recognized qualified Relationship ID after label/order assertions, but saved XML was not dumped. Literal removed versus unbound attribute and the exact intermediate failure remain unobserved. Source composition independently supports the namespace defect. Retain both unqualified runs unchanged, never count them as copied-anchor RED. Adopt bounded namespace-lifetime repair and root-only/alias/shadow/opaque raw-byte/model/own-relationship qualification under F382. Do not patch it incidentally in F348 or add a blanket declaration ignoring actual scope.

F348 may separately qualify an actually locally namespace-closed copied-comment anchor witness after this actual independent escalation, preserving every ID/own-relationship/order/payload/held and saved/reopened assertion, original20legs and the root-only F382 witness. Require a Source assessment and bounded actual premise check retaining generated bytes before a new old/fixed batch. No third guessed assertion relaxation or unchanged retry. Capacity is99stories with original Source/resource limits, immutable49baselines and all final gates unchanged. No Source, runtime, approval, provider completion, baseline repin, push or tag follows registration.


## Fixed-premise finalization amendment, Q-S961-INT-126

Actual independent F348 fixed-premise controller pass1 reports1defect/0smells/0nitpicks in the unexecuted63bb proposal. Its new fixed-only main always raises on TERM during final evidence work and restores the original handler before final SUMMARY persistence, risking replacement/loss of retained first cause and stop disposition. Adopt a separate metadata successor that keeps the capturer through final observations/persistence, defers TERM during finalization, honors pending stop without replacing an earlier exact exception/trace and restores handler/mask only at the proper final boundary. Preserve unblocked TERM in any actual child, existing4c helper, Sourcewrite=false, fixed-only/nooldflip and all artifact/raw qualification boundaries. Preserve the original unexecuted proposal and require bounded controlled finalization cases plus fresh independent review before a runtime grant. No actual signal/runtime defect or product F-ID/source change is inferred. This same-owner private-controller acceptance amendment supplies no copied-premise/RED/GREEN result.


## Diagnostic persistence first-cause amendment, Q-S961-INT-127

Actual independent F362 canonical controller pass3 reports1defect/0smells/0nitpicks in the unexecuted ee5860fa proposal. Its private record primitive can replace an earlier write/fsync exception with a later close exception. INT adopts the recommendation within the existing F362 controller acceptance contract: retain the exact first exception object and saved traceback through close, record a later close fault independently and preserve exclusive fresh paths, full-write/fsync behavior, bounded terminal attempts and failed-durability qualifications. Preserve the failed proposal. Require exact-function synthetic clean/close-only and write-or-fsync plus close deciders and fresh independent review of the frozen successor before execution. This is a same-owner private-controller amendment, with no new product behavior, source repair or runtime failure claimed. Check the corresponding F348 successor primitive for the same concrete path before granting its execution. All prior Source, raw, artifact, process ownership and final gates remain binding.


## Copied-anchor controller ownership amendment, Q-S961-INT-128

Actual independent F348 Base6/Green4 controller pass1 reports1defect/0smells/0nitpicks. The unexecuted proposal sets mutation/incomplete ownership before its truncating open succeeds, allowing a failed initial open to grant later restoration authority over an unrelated hash. INT adopts the same-owner private-controller correction: acquire ownership only after the actual successful open, preserve earlier valid owned state across a later failed restoration open, and refuse foreign drift after an initial failed open without a second truncating open. Retain genuine partial-write recovery, exact first exception/trace, fixed restoration, unblocked children and all Source/artifact/raw qualification. Preserve the failed proposal. Require bounded unchanged/foreign failed-open and genuine partial-write restoration deciders plus fresh independent successor review before execution. This amendment supplies no actual Source failure, copied-anchor RED, all4GREEN or product completion. All original S96.1 gates remain due.


## Row-boundary control coverage, Q-S961-INT-129

F375's regression gate covers finite admitted empty row controls through actual span and both omission setter round trips. Leading, intermediate and terminal boundaries, control raw ordinals, coalescing, insertion ties and serialized order/payload are explicit discriminators. Saved rows and installed consumers carry that same control contract. Existing grammar-premise checks, F293 admission and first errors remain binding. A helper-only or raw-only repair cannot satisfy this gate. Source assessment precedes compilation, and setup/refusal or a missing API cannot count as semantic RED. No new control grammar, API or module is selected.


## Mutant manifest authority, Q-S961-INT-130

F348's mutation gate binds the actual immutable runtime manifest bytes with an exact64character SHA256 before execution. Configuration, code constants and documented authority must agree. Each authenticated variant and its inverse, Source restoration and current-output applicability remain mandatory. A mismatching metadata pin is an admission failure, never a mutant result. Evidence corrections preserve prior immutable proposals and require fresh independent assessment and full authentication without rerunning unaffected historical product checks.


## Diagnostic interval closure, Q-S961-INT-131 and Q-S961-INT-132

F362 diagnostic production intervals close before their Native publication tail begins. A completed replay and its own selected-source tail close before sibling publication opens. Hooks retain original producer, replay, question-mark, putback and installation order. Offline stack matching remains strict. Invalid or ambiguous transitions yield UNKNOWN and never qualify product acceptance. Source observations require independent assessment before execution.


## Diagnostic staging closure, Q-S961-INT-134

A successful diagnostic final-reopen interval requires its actual staging entry, completed preparation and exactly one selected return branch. Once selected, that branch remains terminal until its declared caller closure or legitimate failure propagation. Unrelated work, missing staging observations and incompatible continuations yield UNKNOWN. The classifier never supplies product, provider or final acceptance credit.


## S96.1 authenticated GitHub scope, 2026-11-17

INT registers ten new pending, undesigned/unclaimed stories under Q-S961-INT-135 through144 from the frozen .claude/scratch/S96.1-github-intake-20261117-1 packet and its HANDOVER-ADDENDUM-1 correction. Root authenticated463members,55Git blobs,60exact files and23source pins with661checks/0errors. The tracked source snapshot is095acd3f with two explicitly recorded untracked reviews, reauthenticated atc73b1259, not a clean-snapshot claim. Donor test/timing/Word/independent-review/gate claims remain unverified at their exact heads. No current semantic RED, native failure, source implementation, mechanism approval, push/merge/issue closure or final acceptance follows registration.

PR450 d3c5dc4e, PR4515f4298ff, PR4523513f67c and PR454b2d89422 target released main eb980e94. PR451 inherits449, and452/454 inherit450. I01-I06 retain complete stack/file/body coverage without duplicate adoption or dependency edges. PR448/449 unchanged heads and prior intake remain authoritative within their own scope. Source citations below refer to the pinned canonical input and require current repinning during design. Each new story has provisional size, regression gate and no formal dependency at registration. Actual provider edges require concrete design rather than donor stack order. Normal design, independent contract, claim, actual test-only Base discrimination, implementation, mutants, independent microscope to zero defects/smells/nitpicks, scoped HLD checks, integration and final union remain required.

Original exclusions Issue264/281/377 and Issue381's S97 ownership remain. Issue447/F309, Issue446's full owner union, Issue445/437 performance owners, Issue430/F287 and Issue424/F288 are not closed or replaced. The inaccessible historical0.16.4pair reportedly succeeding in0.17.0 is an unverified disclosure, not a new current defect or synthetic pass. Producer-renumbered bookmark ambiguity remains refusing, no automatic bookmark stripping. ignore_fields retains left-biased cached results including NUMPAGES and compares the declared projection. Character Unicode-scalar output shape remains selected, scalars are not graphemes. Donor Character compaction is UNSELECTED and is not classified as a new F291 bug.

All87intake rows remain accountable in the registration record. C20-C22, P21, N15-N20 and B13-B18 include supplementary or failed/partial donor gates and missing controls, not acceptance. compare(...).is_empty() is diagnostics emptiness, so new tests must independently inspect actual story_revisions and literal physical owner/story/cell/link/marker destinations. Actual Word/Character/Run, default-versus-Run and applicable ignore options remain explicit. Contributor counts,16xfails,3lib/5integration/61Python failures, missing tools and earlier-revision results cannot waive complete current suites or the one authorized final hosted push/owner_compatibility=false dispatch.

Original numerical/resource/final contracts stay exact: strict79flat and5linear, both407protocols, Issue437A282-1/2/3 and Issue445A283-1/2/3/4. Keep25/100 six-run flat large<=1.5*small+5ms with original fresh-sample/minimum rules,250/1000 linear large<=5*small+5ms and actual work<=5*small with no additive count allowance,407mean-of-three plus cold/warm median-of-seven large<=3*max(small,1ms), all three Issue445setter results and same-build Linux Python/CLI<=1.2 including unmet case2. Keep the full F276seven routes/21inputs/213rows/2130paired samples/84untimed chart observations and uncapped Markdown report. Original four Issue446dense/sparse rows, unfavorable samples and exact clocks/subjects/order remain. No new RSS/latency ceiling, source credit, guard elision or normalization of mandatory state follows. Immutable49hash entries, seven samples, actual installed/typing/SDK/Word/WASM/security/archive, F286finalNativeAll/PythonAll/RSS/timing, three-host SemVer/F321 and full verify/review/close gates remain.

### Existing-owner intake riders, no completed-provider reopening

These are constraints and proposed finite acceptance/design follow-ups, not new approved mechanisms, production leases or mutations of completed feature status. Existing sole plans and actual provider evidence remain authoritative. If future design needs new code beyond a completed provider's approved scope, INT must register a successor BEFORE claim. No new implementation is silently assigned to completed F291/F295/F297.

- F294 A294-3/4/5/6 retains current approved R1/R2 only. C04-C07/C11-C14/C18-C19 and N17 require separately reviewed operation-local many-position RunSource/namespace/source-child reads, stretch-signature equivalence and reuse of ONE actually resolved candidate by both existing package/note guards. Source sites are comparison.rs:3738/:3769/:9882/:9919/:10056/:13558/:22245/:22273 and :7251. Preserve every actual reader, Field/private effect, first failure, source/owner projection, invalid/duplicate/out-of-order/unrequested position behavior, original resolved-destination order and memory. Forced prefix and unique-domain alignment already exist, so the donor always-full-LCS diagnosis is stale. NO suffix trimming, including the [a,b] versus [b,b] tie. Residual Run/custody/drawing/package/per-leaf work stays open and measured with the four original dense/sparse rows, default-versus-Run bytes and unfavorable samples.
- F298 A1/A2/A3/A4/A6 owns separately designed selected-cell facts/subtree publication under F297 A1/A5/A6 constraints, P01-P06/P11-P15/P18-P19. Native document.rs:43240/:43271 currently clones a full table, and public doc-hidden candidate/commit methods at :43240/:43289 have compatibility obligations. Binding document.rs:11847/:11944/:11965/:12004/:12065 retains physical owner, alignment and checked reader work. Preserve existing full-table API semantics, or independently review an additive concrete cell API with F321/caller inventory. No same-type rename/semantic narrowing. Prove row/grid/root/namespace/raw/control context, checked resource depth, owner records/routes/index/count/fingerprint/held handles, first tcPr raw shifts, actual changed-cell reader, fallible preflight/commit order and no-op/error/late failure. Model equality is not source/reader authority. Preserve direct/forced fallback, related/nested/control tables, pictures/comments and unrelated Run.text first errors/F310 refusals. No conservative holds_field or omitted-cell state is automatically F286-exempt.
- F295 A1-A4 protocol consumption plus F285 A285-1/3/4/6 retains P07-P10/P16-P17/P20 and C05/C12. Cover all SEVEN actual calls: Cell.text, vertical_alignment, shading, width, set_border, set_margins and cell Paragraph.text, on direct and independently forced checked routes. Include row-count2to40 AND neighbor payload1to100000 axes, real byte-read/owner/staging meters at work sites and sensitivity proving forced route actually performs the checked whole-table read. A flag both routes ignore or a debug-only oracle is not shipping authority. Preserve original three paired Issue445trials, all79flat/5linear/catalogue functionality, strict numerical protocols and unmet<=1.2case2. Donor16xfails and new test_edit_publication_cost.py do not waive gates or authorize a file/module. F295's completed LOCAL provider is consumed, not reopened. New instrumentation code outside its completed scope requires a successor story before claim.
- F286 A286-1to6 and all later whole-state/raw/private/Source/callback/resource/history/memory riders constrain every frame/inventory/performance candidate, including P02/P11/P16/P18. No restored whole-body piece cache, hidden model, extra52MiB, renamed mandatory LocalCell endpoint, omitted-state normalization or changed accepted-error comparison is authorized. Qualify complete final-source modes/held histories/lifetime and RSS once in the planned quiet final campaign. Preserve actual302byte/28ID failed observations and remaining-work qualification, not a claim they passed.
- F287 A287-2/3/4/6/7/8 retains N01-N05/N13-N18 and C07/C14/N17. V1 P/D/O/B reference-enclosing proof, actual one-reference run/wrapper containment, endpoint tombstones, namespace/source bytes, maximum37character names, both author orders/choices and immediate-input atomicity remain. comparison.rs:5403 already counts ALL normal-owner/reference pending work and :5901 retains settlement gates. Do not replace this with donor partial lifetime specials, sibling/adjacency inference or orphan P01 voting. Preserve independent Q28 and Q29/Q-S961-02 disposition, actual RC3packets747eb055/f5819e95/b9abda09/b62433a3,45A/14G, both native output families, exact Word versions/actions, installed Native/Python/CLI and SDK2019/2021. Sanitized16.115/hybrid inputs are not actual16.114.1RC3proof. New ordinary-note and moved-reference work stays in F391/F392 design rather than incidental API narrowing under completed or carried scope.
- F291 A291-1to7 remains completed LOCAL at integrated d0420652b6c8358f61e05c45a8f514fc436d2aa8, provider metadata895303b8e2ad104ea17ac6345f47d19e63fa6f96, preserving C01-C03/C10/C20 constraints. Actual11unique Native,18installed Python+1CLI and exact A291-2twelve/fifteen200paragraph400revision/600public/800XML-run proof remain their own authenticated observations. No timing or whole-final pass is inferred. F295 remains completed LOCAL at fb62fc2fbef085958196976a4f07c579eea81fda with actual LOCAL31/seven policies/strict6,500+2collection and eight custody cases in their distinct scopes. F297 remains completed LOCAL at cbccc10ed9e620cef8667a10599c3b82cf016faf with six predecessor REDs/eight-case LOCAL, Body-key control/RED, reviewed scoped source. Preserve every existing state/head/proof/debt object exactly. Final numerical, catalogue, memory, native and full union remain pending under original owners. Character compaction is unselected, not a new bug or reopened F291.

B08-B10 refusal controls remain shared requirements for F388-F390: physical container-wide disjoint bookmark/comment identity, aliases/opaque lookalikes, actual complete/uncarried fields and raw extra_xml. B11 producer-renumbered _Toc refusal, B12 separate entity observation, B13 unavailable pair, B14 ignored NUMPAGES left bias, B15actual revisions and B16all public/option variants must each survive design. B17private real pairs/workaround and B18partial donor gates remain unverified. No reduced donor13pairs or diagnostics-only helper closes the missing first/middle insertion or isolated middle-deletion/body-control-loss cases.


### F-X383, Compare changed text leaves containing XML character references

**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: 03-architecture.md physical source/owner and transaction lifetime, 04-opc-and-packaging.md preserved XML/relationship identity, 10-bindings-spec.md comparison/resolution/public consumer contracts, 12-testing-strategy.md source-bound old/fixed/native/installed and final qualification.

Q-S961-INT-135 registers ENTITY as pending and unclaimed in NEW-GAPS order. Intake MATRIX rows C08 B12 retain their complete source/claim distinction and missing controls. Sizes are provisional. No formal donor-stack edge is adopted, actual provider dependencies require independently reviewed design before claim.

Source-supported gap, not actual current semantic RED: crates/rdocx/src/comparison.rs:14041 and :14075 accept a single Text event at the changed leaf and refuse GeneralRef after actual model parsing. PR450 and Issue453 report the reference symptom, with exact donor/runtime outcomes still unverified. This is separate from F291 compact Word output and F294 preserved-refusal cost work.

Design bounded Text/GeneralRef handling at the actual leaf depth and exact source-scalar projection. Cover supported named, decimal and hexadecimal references, XML escaping, source shell/attributes and body/related physical owners through actual Native/Python/CLI Word and Character consumers, with both resolution destinations. Keep malformed references, CDATA, nested elements, comments, PI and opaque/current ingress policies explicit. Preserve first errors, Source/resource/Field effects and wrong-source atomic refusal. Do not relax a global XML decoder or Character scalar shape. Repin current source and obtain actual admitted old/fixed discrimination before repair or acceptance.

Registration is not a sole design plan, contract approval, Source lease or test outcome. Use the normal design/start/implement/mutant/microscope/verify/prepare/integrate lifecycle, existing test carriers and actual runtime/artifact/semantic receipts. All shared preservation/rider/final gates above apply, including immutable49hash entries and seven samples.


### F-X384, Preserve equivalent split text within controls fields and text boxes

**Sprint**: S96.1
**Size**: L
**Depends on**: none
**Test gate**: regression
**Spec reference**: 03-architecture.md physical source/owner and transaction lifetime, 04-opc-and-packaging.md preserved XML/relationship identity, 10-bindings-spec.md comparison/resolution/public consumer contracts, 12-testing-strategy.md source-bound old/fixed/native/installed and final qualification.

Q-S961-INT-136 registers RESPLIT as pending and unclaimed in NEW-GAPS order. Intake MATRIX rows C09 C15 C19 retain their complete source/claim distinction and missing controls. Sizes are provisional. No formal donor-stack edge is adopted, actual provider dependencies require independently reviewed design before claim.

Source-supported equivalence frontier, not a new runtime reproduction: crates/rdocx/src/comparison.rs:19503 and :20049 align controls in a separate context, while :13558 restores leaf occurrences. F291/F279b protected-paragraph equality does not authorize equality in every leaf/field/text-box publisher. Donor VML whole-shape revisions and DrawingML/complex/simple-field refusals remain unverified current outcomes.

Design one source-qualified physical-owner equivalence contract with separate inline-control, VML, DrawingML, complex-field-result and simple-field-result rows. Identical text and proved effective/explicit/source formatting must yield actual zero revisions and retain original bytes in all three granularities. Real edits still produce the expected revisions and both exact destinations. Keep field shell lifetime, raw cuts, unknown metadata, formatting changes, complete/incomplete fields, foreign/opaque lookalikes and wrong-source/error controls. No equality or coalescing across physical ownership and no per-leaf reader bypass. Coordinate measured leaf-read work under F294 without adding an unreviewed batching mechanism.

Registration is not a sole design plan, contract approval, Source lease or test outcome. Use the normal design/start/implement/mutant/microscope/verify/prepare/integrate lifecycle, existing test carriers and actual runtime/artifact/semantic receipts. All shared preservation/rider/final gates above apply, including immutable49hash entries and seven samples.


### F-X385, Preserve source correlation for drawing runs at complex field boundaries

**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: 03-architecture.md physical source/owner and transaction lifetime, 04-opc-and-packaging.md preserved XML/relationship identity, 10-bindings-spec.md comparison/resolution/public consumer contracts, 12-testing-strategy.md source-bound old/fixed/native/installed and final qualification.

Q-S961-INT-137 registers DRAWING-FIELD as pending and unclaimed in NEW-GAPS order. Intake MATRIX rows C13 retain their complete source/claim distinction and missing controls. Sizes are provisional. No formal donor-stack edge is adopted, actual provider dependencies require independently reviewed design before claim.

Bounded source-correspondence repair selected for design. crates/rdocx/src/comparison.rs:9475 normalizes the analysis clone, :9536 performs project_source_body and :9896 recaptures model/source snapshots. This supports the normalization/correlation seam, not the donor claimed90successes or an executed current RED. PR450 deliberately retains the refusal, while F291/F294 preserve the old guard domain.

Prove the actual original/normalized model and source relationship at drawing runs beside complex-field Begin/End boundaries. Keep BOTH mandatory checked reads, Field construction/allocation effects, error identity/order and resource accounting. Cover DrawingML and VML, body/related owners, relevant run splits, complete/incomplete field shells, real graph/relationship ownership, late refusal and wrong-owner/source controls through actual consumers. Never skip the second read or treat normalized bytes as original-source authority. Require actual old/fixed source-bound outcomes, both destinations, mutation sensitivity and ordinary scope/final gates.

Registration is not a sole design plan, contract approval, Source lease or test outcome. Use the normal design/start/implement/mutant/microscope/verify/prepare/integrate lifecycle, existing test carriers and actual runtime/artifact/semantic receipts. All shared preservation/rider/final gates above apply, including immutable49hash entries and seven samples.


### F-X386, Keep generated empty run properties from creating false resolved revisions

**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: 03-architecture.md physical source/owner and transaction lifetime, 04-opc-and-packaging.md preserved XML/relationship identity, 10-bindings-spec.md comparison/resolution/public consumer contracts, 12-testing-strategy.md source-bound old/fixed/native/installed and final qualification.

Q-S961-INT-138 registers EMPTY-RPR as pending and unclaimed in NEW-GAPS order. Intake MATRIX rows C17 B15 retain their complete source/claim distinction and missing controls. Sizes are provisional. No formal donor-stack edge is adopted, actual provider dependencies require independently reviewed design before claim.

Source-supported generated-property lifecycle gap whose precise accept_all symptom still needs current reproduction. crates/rdocx/src/revision.rs:2910 and :2930 retain rPr where empty prior pPr/tblPr can elide. Existing F291/F279b tests intentionally distinguish imported absence from explicitly imported empty properties. Neither unconditional equality nor stripping every empty rPr is authorized.

Design exact generated-versus-imported provenance and resolution policy. Qualify accept and reject, save/reopen and a SECOND compare with actual story_revisions().is_empty(), literal formatting/source XML and both expected destinations. Preserve imported None versus explicit empty rPr, attributes/opaque children, effective/direct style semantics, unknown retained payload and original first errors. Compare diagnostics separately from actual revision emptiness. Scope the existing comparison/revision publishers and resource/lifetime effects before any repair, retaining compatible positives and atomic refusal controls.

Registration is not a sole design plan, contract approval, Source lease or test outcome. Use the normal design/start/implement/mutant/microscope/verify/prepare/integrate lifecycle, existing test carriers and actual runtime/artifact/semantic receipts. All shared preservation/rider/final gates above apply, including immutable49hash entries and seven samples.


### F-X387, Track supported run formatting changes within protected owners

**Sprint**: S96.1
**Size**: L
**Depends on**: F-X386
**Test gate**: regression
**Spec reference**: 03-architecture.md physical source/owner and transaction lifetime, 04-opc-and-packaging.md preserved XML/relationship identity, 10-bindings-spec.md comparison/resolution/public consumer contracts, 12-testing-strategy.md source-bound old/fixed/native/installed and final qualification.

Q-S961-INT-139 registers FORMATTING as pending and unclaimed in NEW-GAPS order. Intake MATRIX rows C10 C16 B15 B16 retain their complete source/claim distinction and missing controls. Sizes are provisional. No donor-stack shortcut is adopted. The genuine F-X386 LOCAL provider edge is registered after independent full product contract pass2. Actual provider implementation completion and integrated ancestry remain required before claim.

Explicit behavior support expansion under the standing fix-all direction, not a finding that the existing diagnostic API is broken. ComparisonDiagnostic at crates/rdocx/src/comparison.rs:640 documents retaining original for unrepresentable changes, and :18065-18095 emits diagnostics and original-source publication. Donor formatting-only zero-revision reports are not an executed current regression.

Independently define which qualified run-format differences become revisions inside hyperlink, bookmark and content-control owners, how accept/reject reproduce each input, and which unsupported differences still diagnose or refuse. Preserve existing diagnostic meaning outside the proved supported domain. Cover default/explicit Run, Word and Character, direct/inherited/effective/opaque properties, ignore_formatting, lexical/source ownership, raw cuts, held inputs and public Native/Python/CLI behavior. Assert actual revision membership, diagnostics and both destination values independently, with real-edit/no-op and unknown-property/error controls. No new signature or mechanism is approved by registration.

Registration is not a sole design plan, contract approval, Source lease or test outcome. Use the normal design/start/implement/mutant/microscope/verify/prepare/integrate lifecycle, existing test carriers and actual runtime/artifact/semantic receipts. All shared preservation/rider/final gates above apply, including immutable49hash entries and seven samples.


### F-X388, Compare paragraph count and alignment changes inside table cells

**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression
**Spec reference**: 03-architecture.md physical source/owner and transaction lifetime, 04-opc-and-packaging.md preserved XML/relationship identity, 10-bindings-spec.md comparison/resolution/public consumer contracts, 12-testing-strategy.md source-bound old/fixed/native/installed and final qualification.

Q-S961-INT-140 registers CELL-PARAGRAPHS as pending and unclaimed in NEW-GAPS order. Intake MATRIX rows B01 B02 B03 B08 B09 B10 B15 B16 retain their complete source/claim distinction and missing controls. Sizes are provisional. No formal donor-stack edge is adopted, actual provider dependencies require independently reviewed design before claim.

Issue453case1 is a separate cell-child alignment/revision domain. crates/rdocx/src/comparison.rs:19392/:19403 refuse differing content lengths and :19415 pairs by index, with incompatible-child refusal at :19457 and raw-child guard at :19399. This registration is source-supported, not donor13pairs executed on current source. F293 discardability and F375 cell-vector row-child rebasing remain unchanged.

Design source-preserving paragraph insert/delete/merge/split alignment in the actual retained physical cell, preserving final paragraph ownership, table/grid/row/raw context, unrelated cells and nested tables. Preserve all13donor pairs as separate inputs and ADD isolated middle-only deletion plus first and middle insertion, actual reporter inputs, zero/one/many surrounding paragraphs and literal per-cell/story destinations. Keep successful equal-count bytes and late first errors. Preserve raw/opaque/wrapped-cell refusals, disjoint bookmark/comment identities and complete/uncarried field constraints. Qualify all granularities/relevant ignore flags and Native/Python/CLI save/reopen, actual revision emptiness and accept/reject values, not flattened text or diagnostics alone.

Registration is not a sole design plan, contract approval, Source lease or test outcome. Use the normal design/start/implement/mutant/microscope/verify/prepare/integrate lifecycle, existing test carriers and actual runtime/artifact/semantic receipts. All shared preservation/rider/final gates above apply, including immutable49hash entries and seven samples.


### F-X389, Preserve final paragraph terminators through hyperlink boundary comparison

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X388
**Test gate**: regression
**Spec reference**: 03-architecture.md physical source/owner and transaction lifetime, 04-opc-and-packaging.md preserved XML/relationship identity, 10-bindings-spec.md comparison/resolution/public consumer contracts, 12-testing-strategy.md source-bound old/fixed/native/installed and final qualification.

Q-S961-INT-141 registers TERMINAL-LINK as pending and unclaimed in NEW-GAPS order. Intake MATRIX rows B04 B05 B06 B08 B09 B10 B14 B15 B16 retain their complete source/claim distinction and missing controls. Sizes are provisional. No formal donor-stack edge is adopted, actual provider dependencies require independently reviewed design before claim.

Issue453case2 has a final-mark/terminator contract separate from F291 shape and F294 cost. crates/rdocx/src/comparison.rs:15113 emits deleted plus inserted paragraph, while crates/rdocx/src/revision.rs:2808/:2828 protect the retained final mark. The donor local w:anchor fixture does not establish the reporter external relationship case or current runtime failure.

Design the actual trailing-paragraph rule for body, cell, block-control and related-story containers in BOTH hyperlink gain/loss directions. Require both local-anchor and external r:id forms with actual owner-specific relationship target/type/mode and lexical child/attribute preservation. Add missing body/control loss cases, zero/one/many preceding paragraphs, exact section/paragraph formatting and final cell terminator observations, both destinations and retained-owner refusal controls. Preserve F348 qualified-id anchor semantics, field-excluded cached NUMPAGES left bias, opaque/raw/disjoint marker policies and atomic source state. Actual revisions and literal per-owner package values must be inspected rather than diagnostics-empty alone.

Registration is not a sole design plan, contract approval, Source lease or test outcome. Use the normal design/start/implement/mutant/microscope/verify/prepare/integrate lifecycle, existing test carriers and actual runtime/artifact/semantic receipts. All shared preservation/rider/final gates above apply, including immutable49hash entries and seven samples.


The genuine LOCAL F389-to-F388 dependency is registered under Q199 after independent contract review and provider gate adoption. Actual F388 Native/source/leaf/lifecycle/mutant/microscope/HLD/scoped/prepare/integrated-ancestor evidence is required before consumer implementation. Provider plan approval or reviewed status does not unblock this edge. Final Word/native/installed/schema/hash/resource/union and delivery-ledger debt remains separate.

### F-X390, Carry supported bookmarked heading boundaries during comparison

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X389
**Test gate**: regression
**Spec reference**: 03-architecture.md physical source/owner and transaction lifetime, 04-opc-and-packaging.md preserved XML/relationship identity, 10-bindings-spec.md comparison/resolution/public consumer contracts, 12-testing-strategy.md source-bound old/fixed/native/installed and final qualification.

Q-S961-INT-142 registers HEADING-BOUNDARY as pending and unclaimed in NEW-GAPS order. Intake MATRIX rows B07 B08 B09 B11 B15 B16 B17 retain their complete source/claim distinction and missing controls. Sizes are provisional. No formal donor-stack edge is adopted, actual provider dependencies require independently reviewed design before claim.

Issue453case3 is the source-carried heading/bookmark transition frontier. crates/rdocx/src/comparison.rs:22623 declines Uncarried/overlapping marker changes and :18104 refuses differing boundary structures, with marker disjointness at :22560 and field-owner constraints at :22718. F359/F371 TOC identity work supplies no comparison carry authority. Exact donor/native outcomes remain unverified.

Design source-qualified whole-paragraph replacement only on a proved disjoint supported domain. Cover becomes/stops bookmarked heading beside a hyperlink, reordered/moved heading scopes, both directions, same marker/name elsewhere in the container, complete/incomplete fields, comment ranges/references, aliases and opaque lookalikes. Preserve heading pPr, owned hyperlink graph, raw payload and immediate-input atomicity. Keep producer-renumbered ambiguous _Toc bookmark refusal, no automatic stripping or duplicate authority. Require actual revisions and literal per-story/cell/marker/link destinations through existing Native/Python/CLI consumers and both resolution choices.

Registration is not a sole design plan, contract approval, Source lease or test outcome. Use the normal design/start/implement/mutant/microscope/verify/prepare/integrate lifecycle, existing test carriers and actual runtime/artifact/semantic receipts. All shared preservation/rider/final gates above apply, including immutable49hash entries and seven samples.


### F-X391, Resolve ordinary tracked note owner removal with actual custody proof

**Sprint**: S96.1
**Size**: L
**Depends on**: none
**Test gate**: regression
**Spec reference**: 03-architecture.md physical source/owner and transaction lifetime, 04-opc-and-packaging.md preserved XML/relationship identity, 10-bindings-spec.md comparison/resolution/public consumer contracts, 12-testing-strategy.md source-bound old/fixed/native/installed and final qualification.

Q-S961-INT-143 registers ORDINARY-NOTE in NEW-GAPS order. Its reviewed M/N design is approved and the story remains unclaimed. Intake MATRIX rows N06 N07 N08 N09 N10 N13 N14 N16 retain their complete source/claim distinction and missing controls. Sizes are provisional. No formal donor-stack edge is adopted, actual provider dependencies require independently reviewed design before claim.

Separate ordinary-revision design, not an implicit extension of approved F287 V1 or its narrow legacy exception. crates/rdocx/src/comparison.rs:5157 derives validated units from physical B markers, crates/rdocx/src/revision.rs:632 removes validated definitions and :2808/:2828 retain final-mark guards. Donor markerless/hand-built successes are not actual current Word qualification.

Design actual normal-owner/reference graph proof, whole/partial selection semantics and zero/one/shared/unreferenced controls. Include real Word Track Changes notes WITHOUT a tracked paragraph mark, not only sanitized16.115 or hybrid hand-built fixtures. Without created-part provenance do not infer baseline part absence, let stale orphan P01 vote, delete separator-only parts or bypass unknown/settings/relationship/opaque-note ownership. Preserve independent Q28, Q29/Q-S961-02 limits and existing ordinary partial/refusal behavior unless separately approved. Cover all selectors/authors/dates/ids, both resolution orders/choices, saved/reopened/held immediate-input state, actual native packages and Native/Python/CLI public revision observations. F287 all-normal-owner/reference remaining-work, V1 placement and45A/14G/RC3/native obligations remain intact.

Registration is not a sole design plan, contract approval, Source lease or test outcome. Use the normal design/start/implement/mutant/microscope/verify/prepare/integrate lifecycle, existing test carriers and actual runtime/artifact/semantic receipts. All shared preservation/rider/final gates above apply, including immutable49hash entries and seven samples.


### F-X392, Make moved footnote reference comparisons safe under exact native identity

**Sprint**: S96.1
**Size**: L
**Depends on**: none
**Test gate**: regression
**Spec reference**: 03-architecture.md physical source/owner and transaction lifetime, 04-opc-and-packaging.md preserved XML/relationship identity, 10-bindings-spec.md comparison/resolution/public consumer contracts, 12-testing-strategy.md source-bound old/fixed/native/installed and final qualification.

Q-S961-INT-144 registers MOVED-REFERENCE as pending and unclaimed in NEW-GAPS order. Intake MATRIX rows N11 N12 N14 N15 N16 N18 retain their complete source/claim distinction and missing controls. Sizes are provisional. No formal donor-stack edge is adopted, actual provider dependencies require independently reviewed design before claim.

First authenticate current pending XML and native facts. crates/rdocx/src/comparison.rs:6441 reconciles actual owner/reference units and :7251 verifies destinations. Donor comparison.rs:5950 adds a new pending-count refusal and reports Word could-not-open on one shape, neither an executed current failure nor authority to narrow F287 APIs. Registration selects bounded investigation/design, not an approved refusal or producer.

Independently choose a source-qualified safe exact-identity producer or a specifically approved atomic refusal after actual current source/native discrimination. Cover note inserted before AND after an existing note, swapped notes and a moved footnoted sentence. New-note-after is a required successful positive beside any refusal. Preserve all selectors, exact identities, both destinations, original public errors and immediate-input/held/save/reopen ownership. Never globally reject two-reference cases, reassign identities without contract, relax independent Q28 or infer native safety from diagnostics/self-check alone. Use actual version/action/package-bound Word evidence while retaining F287 original45A/14G, RC3, V1 and complete pending-work guarantees.

Registration is not a sole design plan, contract approval, Source lease or test outcome. Use the normal design/start/implement/mutant/microscope/verify/prepare/integrate lifecycle, existing test carriers and actual runtime/artifact/semantic receipts. All shared preservation/rider/final gates above apply, including immutable49hash entries and seven samples.


## Diagnostic component input binding amendment, Q-S961-INT-145

Actual independent F362 controller6 component-controls pass1 reports1defect/0smells/0nitpicks: the unexecuted harness authenticates its manifest but consumes an unbound INPUT-PINS file, allowing a matching changed pin/fixture pair to evade the intended packet identity. INT adopts the same-owner harness correction. Authenticate the consumed pins against the grant-bound manifest, bind every consumed classifier/catalog/protocol/fixture and parse or execute those same verified bytes. Keep valid failure-receipt authority separate from component admission. Preserve proposal1 and add a discriminating metadata-drift control that keeps the original manifest, changes the pin/fixture pair and rejects before classifier execution. Require a separately frozen successor, fresh independent assessment, Root authentication and a distinct exact execution grant. No actual drift/control result or Source/runtime authority is inferred. Historical Source4 and full F362 remain unqualified, draft and unclaimed with all original gates pending.


## Integration diagnostic framing amendment, Q-S961-INT-146

Actual independent F375 premise-controller pass1 reports1defect/0smells/0nitpicks: the unexecuted parser detects an observation marker within a physical line, then rejects it unless the marker starts that line. The selected libtest command can place its exact test-name preamble before the first println. INT adopts the same-owner private-controller correction. Admit only an exact optional libtest preamble followed by the exact marker, retaining the full physical line and both line and marker byte offsets before decoding its JSON suffix. Reject arbitrary prefixes, duplicate markers and malformed JSON without discarding the retained raw log. Preserve controller4 and frozen Source5, require a distinct successor, bounded framing controls, fresh independent assessment and exact Root authority before execution. No initial XML observation, semantic RED, product fix or final acceptance is inferred. The approved product plan and all fixture/assertion/source bytes remain unchanged.


## Diagnostic custody control amendment, Q-S961-INT-147

Actual independent F362 current-stage/archive controls pass1 reports1defect/0smells/0nitpicks: proposed compiler controls do not compare complete witness maps, and the copy-fault matrix claims successful copy checks that its branch skips. INT adopts the same-owner harness correction. Preserve initial complete current/archive snapshots and assert exact expected membership and full rows after every case, including missing outputs and failed copies. Unreported live drift must not replace its original current witness. Copy-fault expectations must retain original maps and distinguish an attempted copy from a completed archive. Check prior archive metadata and executable mode as well as bytes. Add discriminating memory-only adoption/deletion sensitivity against these checks without changing controller source. Preserve proposal1, freeze a successor and require fresh independent assessment, Root authentication and an exact control grant. No actual controller custody defect, executed control or Source/runtime/provider/final acceptance is inferred. Full F362 remains draft and unclaimed with all original gates pending.


## Diagnostic framing input authority amendment, Q-S961-INT-148

Actual independent F375 framing-controls pass1 reports1defect/0smells/0nitpicks: the proposed harness consumes unbound INPUT-PINS and rereads parser/controller/reference bytes after authentication. INT adopts the same-owner control-harness correction. Authenticate one cached manifest and its exact pins member, then authenticate and consume the same cached parser/controller/old-reference bytes through comparison, compilation and sensitivity. Preserve controls1 and the clean controller5 unchanged. Require a frozen controls successor, meaningful metadata-drift rejection and single-read cached-consumption checks, fresh independent assessment, Root authentication and a distinct exact control grant. Retain all16 framing cases and the old-boundary/new-parser discriminator. No actual drift, parser/control execution, Source5 output or product acceptance is inferred. The approved F375 product plan and all source, fixture and assertion bytes remain unchanged.


## Diagnostic AST toolchain amendment, Q-S961-INT-149

Actual separately authorized F362 stage/archive controls2 returned1 at the first S00 AST digest assertion, before any selected function executed. Metadata-only diagnosis proves all nine exact source hashes and recursive AST field models agree. The author-map hashes match Python3.14 default dumps, which omit empty fields, while pinned Python3.12 default dumps include them. Explicit Python3.14 show_empty=True reproduces the Python3.12 dumps. INT adopts the same-owner toolchain correction. Preserve the failed attempt and original maps. In a fresh successor generate and verify the runtime-consumed map with exact pinned Python3.12.13, record interpreter identity and dump options, and require that actual runtime toolchain. Keep exact source and AST checks, consumed-byte authority, all18 literal case expectations and three custody sensitivities. Do not skip or normalize away the guard. Require fresh independent assessment and exact controls authority before any rerun. No custody/control case, Source diagnostic, product defect or provider/final acceptance is inferred from the setup failure. Full F362 remains draft and unclaimed.


## Row-boundary runtime adjudication amendment, Q-S961-INT-150

Actual independent F375 runtime-evidence pass1 reports1evidence/classificationdefect/0smells/0nitpicks. A single println callsite executes six times per helper invocation. Actual session60204 returned1, with check/build/list0 and selected test101, five clean waits and no final guard errors. Twelve retained observations form six original1435byte buffers followed by six edited1631byte buffers. The original six payload assertions and seven-control grammar checks pass, then the first public span setter, save/reopen and second helper lose raw marker5 and controlC6. The failing assertion is payload preservation after that setter. Earlier before-setter wording and the one-row classifier premise are incorrect and explicitly superseded, while their original reports/seals remain immutable.

INT adopts the independent recommendation after full Root authentication7554checks/8830922267bytes/0errors over all5131source files,1755archives/587current witnesses, actual executable, logs and12buffers. Adopt only bounded public span-growth payload-preservation RED under existing F375 A1/A5. Keep the failed controller result distinct. Intended coordinate/order assertions, inverse span, omission directions and complete Base remain unqualified or unreached as recorded. Correct future collection to the actual per-helper/per-id schedule without changing fixtures or assertions. No rerun solely to fit the old one-row classifier is required. Normal approved F375 product repair may now proceed under a separate sole-writer grant, followed by all six-direction GREEN, installed/compiled-mutant/scoped/HLD/independent-microscope/integration and final gates. This is no feature completion, provider or final acceptance.


## Row-boundary formatting amendment, Q-S961-INT-151

The actual pinned Rust1.97.1 rustfmt check on frozen F375 Source6 returned1. Its three Native table.rs diffs are whitespace layout in the new helper signature, stable control grouping and the owned checked-attribute receiver. Integration has no formatting diff. INT adopts the same-owner formatting correction before the first fixed build. Preserve Source6, its clean independent microscope and the failed check log. Apply only the pinned formatter to that Native carrier. Its exact three layout hunks also remove one optional trailing comma in the unique insert_row_cell signature. Strict whole non-whitespace equality is therefore false and must be recorded. Prove equality after removing only that exact signature comma and whitespace, preserving all literal fixture/assertion bytes. Freeze Source7 and obtain a targeted independent formatting-applicability assessment. Old Source6 GREEN preparation remains unexecuted partial evidence and must not be silently repinned. The fixed runner must bind the new exact source snapshot. No behavior, admission, test expectation, semantic result or final acceptance follows formatting.


## Row-boundary manifest schema amendment, Q-S961-INT-152

Actual Root F375 GREEN7 launch session96379 returned1 and was actually waited. The first inputs_guard rejects Source7 ACTUAL-FORMATTER-RECEIPTS.json before runtime creation or any compiler/test primary. Its hash, byte count, mode and mtime all match. The retained manifest spells the byte-count field size while file_row spells it bytes, so unnormalized dictionary equality reports false drift. INT adopts the same-owner private-controller correction. Preserve GREEN7, its grant and actual failure. Freeze a distinct successor that validates each declared row schema and normalizes only the size/bytes field name while retaining exact values and all other checks. Reject missing, extra and conflicting fields and wrong hash/count/mode/mtime through bounded metadata controls. Require fresh independent assessment, Root authentication and an exact new grant before retry. Product Source7, fixtures and assertions remain unchanged. No Cargo, semantic GREEN, fixture or feature/final acceptance occurred. The newly created empty fixture directory was inventoried and removed with rmdir after retaining its identity.


## Row-boundary control output authority amendment, Q-S961-INT-153

Actual independent F375 GREEN8 protocol pass2 is0defects/0smells/0nitpicks, while its separate file-row controls1 proposal has1defect/0smells/0nitpicks. controls.py:41 creates the argv output directory without binding it to the exact grant or promised fixed path. INT adopts the same-owner control-harness correction. Preserve GREEN8 and controls1 unchanged. Freeze controls2 with an exact grant-bound fresh output path, retaining cached authenticated comparator/controller/frame bytes, all32literal cases and both sensitivities. Require a fresh independent controls assessment, Root authentication and separate exact control authority before executing. The clean GREEN8 protocol verdict stays separate from the unexecuted controls. No source, Cargo, control case, semantic result or final acceptance is inferred.


## Row-boundary mutant assertion amendment, Q-S961-INT-154

Actual independent F375 mutant-design pass1 reports1defect/0smells/0nitpicks. M9 names the later combined serializer/control assertion, but its reverse raw grouping first fails the exact raw-vector equality at Native table.rs:4279. INT adopts the same-owner metadata correction. Preserve proposal1 and its report. In a distinct proposal2 name the actual first assertion and keep the semantic edit, test, every expectation and all other candidates unchanged. Obtain fresh independent assessment before eventual Source/controller authority. All11candidates remain unapplied, uncompiled and unkilled. A future assertion101 must be attributed to its actual reached frontier, with later assertions explicitly unreached. No product defect, runtime branch, compiled kill or final acceptance follows this static finding.


## Row-boundary omission expectation amendment, Q-S961-INT-155

Actual independent F375 runtime-evidence pass2 reports1defect/0smells/0nitpicks. GREEN8 session53493 returned1 and was actually waited, with check/build/two lists0 and first boundary batch101. Three named tests pass. The leading omission function fails Native table.rs:4001 because its complete expected child order omits the legal modeled w:trPr prefix. Actual remaining15marker/control/cell tokens equal the entire expected sequence. The existing setter stores grid_before=Some(1) and the unchanged lower writer emits nonempty row properties first. Root authenticated49277checks/8931363094bytes/0errors, all5131source files,2401archives/587current witnesses, actual executables/logs and six clean waits. The failed batch and its original expectations remain preserved.

INT adopts a test-only successor. Require an explicit exactly-once qualified w:trPr prefix for forward leading/trailing omissions, actual model values and qualified serialized gridBefore=1 or gridAfter=1 with the opposite absent. Span retains no prefix. Inverse None/None leaves an empty properties object whose existing writer suppresses it, so require no emitted w:trPr and keep the full restoration ordering/coordinates. Do not infer emission from Option::is_some, filter properties or drop the complete interleaving equality. Shipping code, all fixtures and product admission remain unchanged. Freeze a fresh Source successor with exact whole inverse and all other files preserved, obtain actual independent microscope/applicability assessment, then a reviewed runner bound to the new source and latest runtime seal. Leading inverse, trailing omission, public integration, F293/issue432, installed/mutant/scoped/integration and all final acceptance remain pending.


## Row-boundary saved-context baseline amendment, Q-S961-INT-156

Actual independent F375 runtime-evidence pass3 reports1defect/0smells/0nitpicks. GREEN9 session23290 returned1 and Root actually waited. Check/build/lists0 and15named Native tests pass. The first controlled public span/save/reopen reaches correct edited coordinates/order/tags and unknown-neighbor checks, then first C0 full CT_Sdt equality fails because retained-input root context has w/keep while modeled serialization adds inherited r/mc/wp. This is a test baseline premise defect, not demonstrated payload loss. Controlled roundtrips run first. Span inverse, leading/trailing, later raw loops, final topology and all15fixture writes remain unreached. Root authenticated53246checks/11077084727bytes/0errors,741runtime members,3047archives/587current witnesses, all5131Source8files and10clean waits. Original failed evidence remains immutable.

INT adopts an integration-tests-only successor. Preserve the literal XML fixture and every full model/raw/coordinate/order assertion. Explicitly parse and serialize the fixture main part through existing lower CT_Document APIs before package installation, then save/reopen and capture the actual comparable baseline. Require a second explicitly modeled no-op save/reopen to preserve all7whole controls with their exact contexts and raw/order facts before semantic edits. A table_mut/drop or plain unchanged save alone cannot establish modeled canonicalization. Do not strip context, weaken PartialEq or derive expectations from edited output. The new premise remains unexecuted until actual qualification.

Keep Native product/test files, dependencies/config/profile and other223compiler inputs unchanged. Through a separate exact input/artifact proof, adopt GREEN9's15actual Native passes as historical Source8 evidence rather than rerun them or manufacture another fresh:false Native binary. A separately reviewed integration-only controller must compile/list the new actual integration artifact, run the two remaining named tests and authenticate all15real fixtures, retaining every prior archive/current union. Actual installed Python, compiled mutants, scoped/microscope/HLD/preparation/integration and all final acceptance remain pending.


## Row-boundary compiler-input schema amendment, Q-S961-INT-157

Actual independent F375 GREEN10 protocol pass4 reports1defect/0smells/0nitpicks. Its compiler-input catalog contains full hash/bytes/mode/mtime records, while both source_guard and native15_guard compare those records with digest strings. The first guard would reject before runtime creation or any compiler/test child. GREEN10 remains frozen and unexecuted. INT adopts the same-owner F375 harness correction under the existing row-boundary story. Validate the exact224row schema and path membership, compare current full metadata with the declared strict comparator and permission-mode conversion, and compare the223 unchanged historical compiler rows as full records. Never skip a guard, discard metadata or silently repin the product Source. Correct the static derivation's claimed changed-function roster against the actual predecessor. Preserve GREEN10, freeze a distinct successor and require fresh independent protocol review, Root authentication and exact execution authority. Source9 and its clean integration-baseline assessment remain unchanged. Historical15Native passes retain Source8/GREEN9 identity. No new runtime, fixture, installed binding, mutant, provider or final acceptance follows.


## Row-boundary outer invocation amendment, Q-S961-INT-158

Root's actual GREEN11 first invocation returned1 at its initial canonical-working-directory assertion. Root launched the outer runner from the worker tree. Runtime creation, grant admission, target guarding and all compiler/test children were unreached. INT adopts the invocation correction within F375: preserve the exact failed launcher log and controller, keep the unused empty fixture directory, issue a distinct successor invocation record and run the unchanged reviewed outer runner from the canonical root. Its inner worker cwd remains controller-owned. No source or guard change, repeated Native test, semantic result or new product finding follows this operator setup failure. All original execution, fixture, installed/mutant/scoped/integration and final gates remain pending.


## F386 raw and modeled input premise amendment, Q-S961-INT-159

Actual historical F386 probe session70109 returned2 after production-library check0, lib-test build0, positive list0 and selected test101, with five safe actual waits. P and F reach admitted expected revision routes and actual resolution observations. E-P then stops at its input premise: qualified raw self-closing rPr is present, while the lower parser models properties as None. The classifier shares the same mistaken raw-versus-model presence expectation and stops at row74. Complete six-case collection remains false. INT adopts the same-owner F386 test/capture correction: preserve literal fixtures and all semantic destination/assertion data, require separate hardcoded raw and modeled presence for existing self-closing forms in both consumers, and retain paired empty tags as a distinct unqualified form. Do not alter the lower parser, normalize equality or promote the partial run to full product RED. Freeze a separately reviewed Source/protocol successor before execution. Reuse only the same already owned physical probe tree and its exclusive target after exact old-source/runtime/artifact/archive preservation and current resource admission. No plan approval, implementation claim or feature/provider/final acceptance follows.


## F362 copy observation anchor and phase amendment, Q-S961-INT-160

Actual independent F362 copy-observation design pass1 reports0defects/0smells/1nitpick. Its handover names template.rs1918-1920, while the actual pinned Source4 compose/repeat/finish calls are1908-1910. INT adopts correction in an immutable proposal successor and requires a fresh pass with zero findings in all categories. Adopt only four existing Native cfg(test) tape markers around actual compose and repeat, with enabled-before-operands and successful after markers only. A completed public Err plus qualified observer can narrow the failed public call, never its lower guard or copied/added/allowance/emitted values. Those remain UNKNOWN. A separately authenticated Source5 may use the same owned Source4 physical tree and exclusive target, preserving complete Source4 before bytes/fullstats, full inverses, CP48/49 qualified history, actual artifacts and archive/current witnesses before overwrite. This supersedes future old debug-map availability, not historical evidence. No target is shared between trees. Source mutation and compilation require later exact grants after the corrected review and resource admission. Full F362 remains draft with all provider, hard202, same-reader identity, factory0, borrowed Program/Item and final obligations pending.


## F386 premise helper caller amendment, Q-S961-INT-161

Actual independent F386 input-premise proposal pass1 reports1defect/0smells/0nitpicks. Root's unexecuted candidate changes helper arity but misses the later literal-destination call in both Native and classifier consumers. It would fail Rust compilation and later Python invocation. INT adopts the same-owner correction in a distinct preserved proposal successor: thread the explicit modeled expectation through all original, edited, Accept and Reject premise calls. Correct the false entire-suffix byte-equality claim because those callsites must change. Preserve every actual comparison, resolution, destination raw/model assertion, route, count, atomicity, reopen and repeat check. No candidate is applied or executed until fresh independent assessment reaches zero defects, smells and nitpicks. Preserve proposal2 and the failed historical probe without inventing semantic or runtime proof.


## Installed direct-probe evidence amendment, Q-S961-INT-162

Pinned Maturin sources synchronously wait for direct rustc version and selected Python metadata probes through Command.output, check status and parse the captured output. The ordinary Maturin binary does not expose successful child PID, raw output, status or individual wait receipts. INT adopts the bounded source-supported route for F375 installed qualification: authenticate the pinned Maturin distribution and binary, preserve its actual outer wait, require the exact Cargo role sequence and actual interpreter configuration and installed outcomes. Record direct probe details as individually unobserved. Do not add an interpreter or compiler trampoline or invent nested receipts. Actual Cargo capture still waits and archives every reported output before replaying stdout. This acceptance clarification supplies no installed result, control execution or build authority. Full typing and final riders remain pending.

## F386 controller handover citation amendment, Q-S961-INT-163

Root preauthentication found that frozen controller2 HANDOVER names Source pass3 with the incorrect digest c24eb04d. Its actual INPUT-PINS correctly binds the final independent report d33fadb79528d171e4760aaeccf0e5197378de7e0359c0f47396c809185e4cd6. INT adopts an explicit immutable erratum envelope for the handover citation, preserving the original packet and executable bytes. The successor review and execution grant must bind the corrected final report and this erratum, with no weakened input guard or silent report replacement. No compiler, test, protocol or semantic result follows this citation correction.


## F362 target identity admission amendment, Q-S961-INT-164

The actual Source4 target ownership receipt records the exclusive tree and target paths but no device, inode, uid or mode. Historical directory identity continuity is therefore unobserved. INT adopts an explicit fresh admission for the same existing target path and same physical diagnostic tree. Before a later build, verify ownership, non-symlink paths, idle processes, free locks and every original archive and current output witness, then bind the actual current directory identity in the new grant and guard it continuously. Preserve the original incomplete receipt and all historical runtime evidence. Do not invent an original inode, recreate the target, share it with another tree or treat this prospective admission as an executed check.


## Installed controlled profile amendment, Q-S961-INT-165

Actual independent F375 installed executable pass1 reports this defect in frozen candidate1. The installed candidate removes controlled Cargo profile environment values while requiring opt-level1 in actual extension artifacts. Preserve explicit reviewed dev/test opt1, debug2, assertions and overflow settings in the exact environment and guard the actual resulting profile. INT adopts correction within the existing F375 harness. Preserve candidate1, freeze a separately authenticated successor, add a discriminating genuine control and obtain a fresh independent pass before execution. No control, installed test, wheel build or feature acceptance follows.

## Installed process observer wait amendment, Q-S961-INT-166

Actual independent F375 installed executable pass1 reports this defect in frozen candidate1. The installed candidate starts a ps child and calls communicate with a timeout without guaranteed finalization. Retain actual child ownership on every path, preserve the first fault and actually wait after bounded termination before declaring the observer complete. INT adopts correction within the existing F375 harness. Preserve candidate1, freeze a separately authenticated successor, add a discriminating genuine control and obtain a fresh independent pass before execution. No control, installed test, wheel build or feature acceptance follows.

## Installed stream thread startup amendment, Q-S961-INT-167

Actual independent F375 installed executable pass1 reports this defect in frozen candidate1. The Cargo shim relinquishes a spool descriptor before its reader thread starts. A Thread.start failure can lose descriptor and pipe ownership. Transfer ownership only after successful startup and close every still-owned descriptor and pipe while preserving the first failure. INT adopts correction within the existing F375 harness. Preserve candidate1, freeze a separately authenticated successor, add a discriminating genuine control and obtain a fresh independent pass before execution. No control, installed test, wheel build or feature acceptance follows.

## Installed boundary notices amendment, Q-S961-INT-168

Actual independent F375 installed executable pass1 reports this defect in frozen candidate1. The installed controller validates delivered failure notices only inside the build admission branch. Prepare, install and test can therefore return success after a boundary notice. Validate and retain every delivered or pending notice across all phases and helper restoration, with accurate first and supplemental failure ordering. INT adopts correction within the existing F375 harness. Preserve candidate1, freeze a separately authenticated successor, add a discriminating genuine control and obtain a fresh independent pass before execution. No control, installed test, wheel build or feature acceptance follows.

## Installed fault record binding amendment, Q-S961-INT-169

Actual independent F375 installed executable pass1 reports this defect in frozen candidate1. The installed controller hashes a fault record and later reopens it to interpret its meaning. Replacement between reads can bind different content to the recorded digest. Interpret the exact authenticated bytes from a stable owned read and retain that same content and identity in the evidence. INT adopts correction within the existing F375 harness. Preserve candidate1, freeze a separately authenticated successor, add a discriminating genuine control and obtain a fresh independent pass before execution. No control, installed test, wheel build or feature acceptance follows.

## Installed output directory traversal amendment, Q-S961-INT-170

Actual independent F375 installed executable pass1 reports this defect in frozen candidate1. The installed archive walker uses os.walk without an error handler and can omit unreadable descendants. Traversal failures must remain explicit first or supplemental faults and must prevent successful complete-output custody. INT adopts correction within the existing F375 harness. Preserve candidate1, freeze a separately authenticated successor, add a discriminating genuine control and obtain a fresh independent pass before execution. No control, installed test, wheel build or feature acceptance follows.

## Installed Cargo LF framing amendment, Q-S961-INT-171

Actual independent F375 installed executable pass1 reports this defect in frozen candidate1. The installed Cargo parser uses Unicode splitlines, which splits valid JSON strings containing U+2028 or U+2029. Split only the actual LF stream framing, retain physical bytes and reject genuinely incomplete or malformed records without changing valid JSON string contents. INT adopts correction within the existing F375 harness. Preserve candidate1, freeze a separately authenticated successor, add a discriminating genuine control and obtain a fresh independent pass before execution. No control, installed test, wheel build or feature acceptance follows.

## Installed Maturin stage bytes amendment, Q-S961-INT-172

Actual independent F375 installed executable pass1 reports this defect in frozen candidate1. The installed controller accepts surviving staged bytes without correspondence checks when the original artifact already equals the wheel payload. Every surviving stage must match an explicitly allowed original or retained patched payload, with exact provenance and unexplained bytes refused. INT adopts correction within the existing F375 harness. Preserve candidate1, freeze a separately authenticated successor, add a discriminating genuine control and obtain a fresh independent pass before execution. No control, installed test, wheel build or feature acceptance follows.

## Installed bridge retained artifacts amendment, Q-S961-INT-173

Actual independent F375 installed executable pass1 reports this defect in frozen candidate1. The all15 bridge discards its saved packages and per-stage fact sets after checking them. Retain both saved packages and all three literal fact sets for each input under each installed interpreter, together with raw output and complete package membership and payload correspondence. INT adopts correction within the existing F375 harness. Preserve candidate1, freeze a separately authenticated successor, add a discriminating genuine control and obtain a fresh independent pass before execution. No control, installed test, wheel build or feature acceptance follows.

## Installed marker lexical ownership amendment, Q-S961-INT-174

Actual independent F375 installed executable pass1 reports this defect in frozen candidate1. The bridge checks literal raw-child bytes using a whole-document substring count. That does not bind exact lexical bytes to the associated marker. Capture and compare the exact qualified marker child span and retain namespace and neighboring-node checks without accepting a matching literal elsewhere. INT adopts correction within the existing F375 harness. Preserve candidate1, freeze a separately authenticated successor, add a discriminating genuine control and obtain a fresh independent pass before execution. No control, installed test, wheel build or feature acceptance follows.



## Native replay storage duplication, Q-S961-INT-175

Register F-X393 in S96.1 under the standing fix-every-finding ruling. Historical Source5 session49018 has check/build/list0, selected101, five safe waits and a qualified final replay interval with join success followed by repeat entry and the unchanged public preflight Err. Lower guard and ledger values remain UNKNOWN. Source inspection finds that TemplateReplay and per-item replay retain both owned raw bytes and a ScopedWordSource, requiring a second full carrier merely to finish one into raw. This is separate from F-X362 inventory range borrowing.

INT adopts design of one concrete private scoped-Source or genuinely unscoped-owned storage representation. Borrow existing ScopedWordSource.as_bytes for read-only comparison, parsing and assembly. Materialize only when an actual consumer needs independent owned output, preserving every real copy charge, operation identity, source map, current/original roles, namespace and error order. Audit nested edits, scalar mutation, gap/final assembly, raw fallback, related parts and wrappers. No unmetered to_vec, quota increase, skipped reader, no-tag shortcut or new public accessor/flag is authorized.

F-X393 follows the completed F-X331 provider. F-X362 now also requires F-X393 before its full LOCAL provider checkpoint, while retaining F-X331/F-X363 and every original 18-criterion, hard202, SAMEreaderArc and factory0 obligation. Historical diagnostic success in narrowing a call is not current-source RED, a sufficient eligibility rule or feature completion. A sole design, independent closure, current-source discriminators, mutants, microscope and scoped/final gates remain required.

### F-X393, Borrow replay Source bytes without duplicate retained buffers

**Sprint**: S96.1
**Size**: M
**Depends on**: F-X331
**Test gate**: regression
**Spec reference**: 03-architecture.md operation-local Source ownership, 04-opc-and-packaging.md bounded Source publication and template replay, 10-bindings-spec.md checked template consumers, 12-testing-strategy.md source-bound regression and resource qualification.

Q-S961-INT-175 owns the Native dual-buffer replay finding. In frozen diagnostic Source5 template.rs:1670 and:1894 to:1950, the raw/source pair retains joined Source and pays repeat_source solely to finish another carrier into raw. Lower document.rs:5764 already exposes a borrowed read-only byte view. Actual public-copy interval evidence does not reveal lower counters or establish a current canonical RED.

Design one private concrete storage choice for scoped Source or genuinely unscoped owned bytes. Every existing byte consumer must have explicit borrowing or genuinely charged materialization semantics. Preserve current/original/Field authority, errors and callbacks, source intervals, namespace closure, nested edits, final publication and all F362/F353 contracts. No hidden clone, broad aliasing permission, reader bypass, quota change, public API, flag, crate or module is adopted. Original inventory Program/Item range borrowing remains F-X362.

Use existing test carriers for byte-equivalent ordinary no-tag replay, real and nested edits, required owned outputs, unscoped fallback, all related physical owners, stale/foreign state and late errors. Require actual current-source old/fixed distinction, exact resource effect observations, mutation sensitivity, independent contract/microscope and scoped verification. Full Native/Python/CLI, hard202/SAMEreaderArc/factory0 composition, hash49, Word/schema and final resource gates remain pending. Registration adopts the recommendation for design only, with no approval, claim or source grant.


## Exact custody capture binding, Q-S961-INT-176

Actual independent CP50 protocol pass1 reports1defect/0smells/0nitpicks. The copy script checks the admitted CAPTURE digest only initially, then can copy and certify a changed capture file while using earlier loaded entries. INT adopts a same-owner custody protocol correction. Retain one exact admitted CAPTURE full row and digest, check them in every guard, copy against that retained row and write the final manifest from the admitted digest after a final recheck. Preserve proposal1 and the failed review. Freeze a separately reviewed successor before any capture or HOME copy. Root adoption must independently authenticate the exact admitted capture and all selected/prior payload correspondences. No source, runtime, cleanup, capture or custody acceptance follows this amendment.


## Control evidence symlink custody, Q-S961-INT-177

Root actual control-result copy1 followed a deliberately cyclic C12 test symlink and failed. The actual18primitive and35remediation controls remain passed, with original private results unchanged. INT adopts non-following evidence custody within the existing F375 harness: preserve the partial failed copy and refusal, verify each regular file by exact bytes and metadata, and record symlink lstat plus literal target separately without dereferencing or silently recreating it. Documentary link records are not a replayed control filesystem. Preserve original private evidence until full correspondence and cleanup decisions. No product, installed, full70carrier or build acceptance follows this copy correction.


## Callable full-carrier boundaries amendment, Q-S961-INT-178

The full70 carrier cannot honestly reach the existing controller-only post-Maturin qualification and preoverwrite capture blocks without claiming prior full70 adoption. INT adopts minimal private pure-boundary extraction in an inert Code3 successor so tests call the actual blocks directly. Preserve whole original bodies, order, errors, one-build authority and all guards. Never fabricate an adoption witness or replace production code with a trace model. No new public API, flag or production observer is selected. Preserve immutable Source2 and its separately attributed53passing bounded controls. Freeze the successor and full-carrier scope for fresh independent review, Root authentication and exact grants before any control execution. Actual full70, prepare/build/install/test phases and product acceptance remain pending.


## Failed-stage survivor custody amendment, Q-S961-INT-179

Source2 qualify_stage reads and validates the restored original before retaining a surviving Maturin stage. Missing or changed originals and unexplained survivor bytes can therefore fail without stage custody, contrary to C33. INT adopts protected failure finalization in a distinct Code3 proposal: retain actual surviving stage bytes even when correspondence fails, keep the original first exception and traceback primary and later custody faults supplemental, and never convert an unqualified archive into build success. Cover all affected restoration and validation failure branches, not one missing-file example. Preserve immutable Source2 and its separately attributed53passing bounded controls. Freeze the successor and full-carrier scope for fresh independent review, Root authentication and exact grants before any control execution. Actual full70, prepare/build/install/test phases and product acceptance remain pending.


## Custody enumeration errors, Q-S961-INT-180

Root and the actual independent CP50 reviewer identified a new directory-enumeration defect after clean pass2. files uses os.walk without onerror. Unreadable roots or descendants can be omitted consistently, and three selected proof directories have no manifest or catalog that forces their omitted files to be read. Repeating the same incomplete membership does not qualify completeness. INT adopts explicit propagation of the actual enumeration OSError in a separately frozen successor, with unreadable-root and descendant discriminators. Preserve proposal2 and its clean review as historical. No capture or HOME copy has run, and no Source or custody data is changed by this finding. All exact payload, CAPTURE and fresh-destination guards remain required.


## Documentary fixture empty directories, Q-S961-INT-181

Actual CP50 capture1 exited1 before capture or HOME creation. The exact regular-member ancestry allowance correctly refused an existing empty directory inside the documentary C16 fixture. The canonical246-member packet and its source controls remain unchanged. INT adopts a separately frozen successor with explicitly enumerated, observed empty documentary directories and exact identity and emptiness guards, subject to independent review. No dynamic unknown directory, compiler Target, private fixture, symlink or cache waiver is permitted. Preserve proposal3, its historical clean review, the actual refusal log and the failed capture grant. No copy, repair, deletion or product acceptance is implied.


## Pinned source module path classification, Q-S961-INT-182

Actual CP50 capture2 exited1 before capture or HOME creation because the pinned Maturin source module src/target was classified as a compiler cache. Static full selected-root, tracked-source and specific-prior path inspection found only this one source directory and its five declared Rust source members beyond the already qualified documentary fixtures. INT adopts a separate successor with a finite manifest-bound source-module path exception, exact membership and source identity guards. Unknown descendants, symlinks, private fixtures, compiler targets and arbitrary cache directories remain refused. Preserve proposal4, its historical review, the actual refusal log and frozen failed grant. All source catalogs, retained archives and prior custody remain unchanged.


## Mixed current-property authority, Q-S961-INT-183

Actual independent F-X386 review records D1. INT adopts the recommendation: Compose the edited supported property delta and actual property presence with original unsupported root attributes, opaque children and namespace obligations. Specify the exact source split in the existing publisher for both-present mixed opaque cases. Preserve compatible successful paths and diagnostics, with literal pending/resolved/reopened destination tests. Wholesale edited opaque adoption or a new broad refusal is not the repair. Register this finding in S96.1 under its existing owning story. The reviewed source stays immutable and remediation is a separate author phase. No control, design approval, product pass or status transition is inferred.


## Selected numbering marker validation, Q-S961-INT-184

Actual independent F-X386 review records D2. INT adopts the recommendation: Route every selected numbering marker through the owned provenance validator after its existing descendant and retained-child work, before either successful return. Retain unselected, unmarked and foreign behavior. Add selected malformed-owned, unselected and compatible controls plus an existing retained-child failure to prove old error priority. Register this finding in S96.1 under its existing owning story. The reviewed source stays immutable and remediation is a separate author phase. No control, design approval, product pass or status transition is inferred.


## Actual OUT_DIR mutation frontier, Q-S961-INT-185

Actual independent F-X375 review records D11. INT adopts the recommendation: Bind C17 to the actual reported-output archive frontier after Cargo completion and directory enumeration. Require evidence the mutation completed and the specific membership or fullstat refusal occurred. An attempted event or unrelated early fixture error cannot pass. Audit the shared archive frontier used by TERM controls. Register this finding in S96.1 under its existing owning story. The reviewed source stays immutable and remediation is a separate author phase. No control, design approval, product pass or status transition is inferred.


## Actual wait interruption evidence, Q-S961-INT-186

Actual independent F-X375 review records D12. INT adopts the recommendation: Synchronize wait controls to the real owned-Maturin stdlib wait and retain the actual exception frontier, matching child, first object and saved trace. A marker written before actual_wait is insufficient. Unreached timing remains failed or pending. Preserve the frozen helper and actual handler admission. Register this finding in S96.1 under its existing owning story. The reviewed source stays immutable and remediation is a separate author phase. No control, design approval, product pass or status transition is inferred.


## Independent callable admission discriminator, Q-S961-INT-187

Actual independent F-X375 review records D13. INT adopts the recommendation: Add a current-handler negative fixture with the exact admitted code and foreign globals, isolating the module admission condition without invocation or delegation. Isolate other independently promised callable predicates and retain a genuine installed-helper positive. Do not weaken production admission. Register this finding in S96.1 under its existing owning story. The reviewed source stays immutable and remediation is a separate author phase. No control, design approval, product pass or status transition is inferred.


## Actor-owned exceptional child custody, Q-S961-INT-188

Actual independent F-X375 review records D14. INT adopts the recommendation: Finalize every nonexempt actor-owned observer and wrapper on timeout, stream, deadline or persistence failure. Preserve first exception and trace, bound and record actual waits, close pipes and match launch inventory to wait custody. Unresolved ownership stops dependent work. Keep the separately authorized S24 and S28 negative historical limits distinct, with no stronger signal or unrelated process action. Register this finding in S96.1 under its existing owning story. The reviewed source stays immutable and remediation is a separate author phase. No control, design approval, product pass or status transition is inferred.


## Persisted empty property form, Q-S961-INT-189

F386 remediation found a further concrete ambiguity in the unapproved prior/current-only marker. A pending nonempty rPr containing rPrChange loses whether the edited empty owner was self-closing or paired. Existing parsing deliberately maps self-closing empty to modelNone and paired empty to Some(default), so raw presence alone cannot qualify A3/A7 after pending save and reopen. INT adopts a minimal persisted source-state contract that distinguishes prior absence, current absence and current self-closing empty where those are the actual source-backed property-delta states. Use one coherent qualified state grammar with no both flag or blanket empty normalization. Prove whether preserved raw prior already supplies its own empty form, retain original opaque/root/QName authority and reject only declared contradictory envelopes. Close exact producer/resolver/first-error and namespace rules before fresh full contract review. The plan stays draft and no product source or runtime result is supplied.


## Ordinary child wait receipt types, Q-S961-INT-190

The actual independent F375 outcome-admission design pass1 records one representation gap. Its only safe wait type requires supervised group-owner flags from an exact receipt, while genuine ordinary Cargo, actor-wrapper and ps child receipts have direct waits without those group flags and may share a still-live parent group. INT adopts distinct, explicitly scoped supervised-group and ordinary-direct-child evidence alternatives with a closed authentic resource roster. Never omit ordinary waits, fabricate groupGone or relabel a historical unsafe lease. Keep only the two named S24/S28 negative exceptions, all other waits and final resource closure strict. Refresh the exact literal row map and source pins to the frozen repaired carrier before further admission review. Schema shape alone remains no actual validator, adoption or build authority.


## Actor pre-entry lifetime proof, Q-S961-INT-191

Actual independent F375 carrier pass4 records D15. A valid early helper TERM can finish the newly launched Python Maturin process before its actor finalizer runs, so unconditional actor-roster reading rejects a legitimate launch-frontier outcome. INT adopts explicit startup and entry correspondence or separately proved pre-entry closure, with the actual helper launch, bounded wait and group closure retained. A missing roster alone never proves zero children. Require full launch-versus-wait and pipe custody for every actor that entered and child it launched, including a child launched before later receipt persistence fails. Preserve the exact before-Popen and primary-launch injection, the frozen helper and the separate S24/S28 historical exceptions. A new immutable successor and independent pass precede all control execution.


## Shared actor-entry consumers, Q-S961-INT-191 follow-up

Independent F375 carrier pass5 retains D15 on S15 persist-primary-launch and persist-observed. Both can enter helper cleanup before the actor finalizer, but the Carrier3 entry barrier names only three other rows. See helper_edges.py:164 and cases.py:53 in the frozen Carrier3 packet. INT adopts one shared actual known-Maturin owner/group entry invariant before helper-owned TERM, preserving exact injection points, immutable helper behavior, bounded startup refusal and the separate source-proved pre-entry negative. Never add another case whitelist or infer zero children from a missing file. All138 variants remain unexecuted.

## Instrumentation ownership and first outcomes, Q-S961-INT-192

Independent F375 carrier pass5 registers new D16 under F-X375. Frozen Carrier3 helper_edges.py:110 and edges.py:194 perform fallible logging after real Popen but before transferring the handle, while pipeline.py:164 does not finalize those edge-owned children. The same adapters can replace actual wait errors or returns, successful TERM accounting and handler installation with later logging failures. INT adopts protected real ownership before instrumentation, actual known-handle cleanup when handoff fails, and preservation of actual operation returns or first exception and saved trace. Later observer errors remain supplemental and refuse credit after owned cleanup. Apply the invariant across both adapters and their wait, signal and handler consumers, with focused actual future persistence faults. Never fabricate waits, add KILL, signal unknown processes or introduce another group rescue owner. Normal remediation and fresh independent review precede all controls.

## Cell merge observer transport, Q-S961-INT-193

F388 draft closure discovers a bounded mechanism gap, not an executed product regression. comparison.rs:24298 calls the private Accept/Ids observer with actual source leaves, while revision.rs:2792-2795 refuses paragraph merging whenever any leaf is active. Required final-deletion L02 cannot be proved by assembly offsets alone. INT adopts a minimal private same-story transport extension limited to Accept/Ids, actual qualified t or delText leaves and a contiguous modeled paragraph chain under the same qualified cell. Preserve the exact empty-observer path and existing explicit observer Reject refusals. Require no crossed or retained table, opaque gap or missing terminal partner. Shift only newly rendered leaf updates at each actual child append and once at the merged parent append. Never clear leaves or bypass source checks. The Reject-only property replacement guard at revision.rs:2588-2595 remains unchanged. F-X388 owns concrete callable, source grammar, nonempty L02 and refusal evidence in its sole draft. No Source grant, runtime pass, new dependency or implementation readiness follows this design decision.


## Shared Field formatting acceptance closure, Q-S961-INT-194

Actual independent F387 contract pass1 records D1 at .claude/plans/F-X387-design.md:77/:134/:225. Required shared Begin, shared End and mixed result physical fixtures and literal emitted owner counts remain deferred beyond approval, although lower text.rs:23013/:23028/:23048 enforces actual split-run and typed-boundary correspondence. INT adopts explicit source-shaped positive and negative fixtures, actual physical run/source-fragment mapping, literal Run/Word/Character counts and both policy destinations before approval. Retain two checked reads, exact shared-span grammar and Field policy. If source inspection cannot establish those facts, keep approval blocked and obtain bounded characterization. Runtime execution remains distinct and pending. No virtual-Field count or omitted positive replaces this contract.

## Subsequent formatting comparison lifecycle, Q-S961-INT-195

Actual independent F387 contract pass1 records D2 at .claude/plans/F-X387-design.md:117/:132/:139/:142/:152. Intake B15 requires a subsequent comparison with actual revision emptiness, while the draft concretely describes repeated resolution only. INT adopts explicit post-Accept and post-Reject save/reopen, then actual compare against each respective policy baseline with the same effective options and named direction. Inspect Native compare_with_options and story_revisions, installed Python compare and revisions, and actual CLI compare/list. Preserve ignored and original opaque authority in expected baselines. Assert literal per-owner/raw/package values and actual empty all-story revisions independently of diagnostics. Keep repeat resolution as a separate idempotence control. Normal sole-plan remediation and fresh independent full review precede approval.


## Terminal replacement observer composition, Q-S961-INT-196

F389 source closure discovers another bounded new-domain mechanism requirement. The real paired-textbox projection at comparison.rs:24298 can retain nonempty preceding leaf observations, while revision.rs:2792 refuses a later body or block-control paragraph merge whenever any leaf is active. F388 deliberately admits only its same-cell case. INT adopts a separate minimal F389 private exception for the positively proved terminal two-paragraph replacement under the actual paired wrapper body or inherited block sdtContent, Accept/Ids only, selected insertion and deletion marks on the first paragraph and a retained terminating partner. paragraph_children_xml at comparison.rs:18744 takes shared Metadata, so these whole-paragraph publishers create no leaf publications inside that pair. Require all actual observed qualified text leaves outside the chain, no table, raw or meaningful gap ambiguity, and preserve F388's cell helper. Keep every other ordinary, Reject, scope and source refusal. Real nonempty preceding-leaf projection, exact retained maps and an in-chain-leaf refusal must discriminate this exception. No broad observer transport, cleared proof, executed regression or implementation permission is inferred. F-X389 owns the concrete source-shaped callable and evidence contract in its sole draft.


## Draft prose gate correction, Q-S961-INT-197

F387 revised draft adoption actually found one prose semicolon at .claude/plans/F-X387-design.md:118. The author replaced it with a sentence boundary and reran the exact-plan prose gate successfully before handback. INT adopts that correction. Final blocked draft6052c484 differs from private frozen revision70e823ca only by that punctuation. No behavior, provider approval, runtime result or status change is inferred. Q194 imported-state characterization remains a separate factual blocker, and Q195 subsequent-comparison remediation still needs independent review.


## Real interruption and logger finalization, Q-S961-INT-192 follow-up

Actual independent F375 carrier pass6 closes D15 in source and retains D16. Frozen Carrier4 support.py:144 catches a genuine admitted helper-handler InterruptedError during observer persistence and can continue into actual_wait instead of preserving immediate unwind. InterruptedError is an OSError subclass, so type narrowing alone is insufficient. support.py:34/:48 can also let later RAW_CLOSE replace an earlier write or fsync exception. INT adopts separation of real control exceptions from observer persistence retention, preserving actual handler frontier, first object and saved trace through safe handoff or actual known-handle closure. Logger descriptor finalization must keep the first write/fsync failure primary and later close failures supplemental. Require genuine installed-handler signal controls inside logging and paired write/fsync-then-close faults. Keep helper, actual waits/pipes/TERM accounting and all prior source-closed controls intact. All161 variants remain unexecuted. Separate normal remediation and fresh independent review precede any control grant.


## Terminal cell witness handoff, Q-S961-INT-198

Actual independent F389 full contract pass1 records D1 at .claude/plans/F-X389-design.md:88-93. Its F389-owned extracted cell emitter receives alignment and carried paragraphs but not the actual TerminalHyperlinkPair source/bindings witness required by the same contract's per-entry lexical restoration. INT adopts an explicit optional borrowed pair operand passed from the actual admitted compare_cell_from_xml record and consumed while finalizing corresponding emitted entries before assembly, root restoration and proof publication. The unchanged F388 structural path passes None. Reconcile signatures, consumer map and cell alias/unknown-attribute/external-id discriminators. No undeclared side channel, post-hoc guessed source or unused future provider hook is authorized. This is a design finding, not observed runtime source loss.

## Provider HLD timing before LOCAL completion, Q-S961-INT-199

Actual independent F389 full contract pass1 records D2 at .claude/plans/F-X389-design.md:163. Its proposed genuine F388 LOCAL gate places HLD among final debt, despite the existing provider contract and workflow requiring its named HLD impact before verification. INT adopts all five provider HLD updates before local scoped verification, structured preparation and integrated dependency-prefix checkpoint. Preserve the actual Native source/lifecycle/observer tests, meaningful mutants, independent zero-finding microscope, scoped evidence, structured handoff and integrated source ancestor. Final public/native/schema/resources/hash/publish/Word qualification and final completion ledgers remain explicit debt. A separate independently reviewed F388 LOCAL-gate amendment and genuine F389 dependency registration still precede dependent approval. Provider implementation and actual LOCAL completion still precede consumer implementation.


## Characterization occurrence evidence, Q-S961-INT-200

Actual independent F387 characterization protocol pass1 records D1. Proposed test insertion:49-76 omits required actual role/story/owner/source/parent ranges, per-Some fragment hashes and prepared result-owner counts. Model Debug strings or manually labelled roles do not supply actual prepared consumer occurrences at comparison.rs:10515/:21789/:21820. INT adopts structured complete bridge/source bytes and hashes, explicit owner counts and actual source-qualified occurrence associations or honest unavailable events. Separate extra observer work from actual public consumer evidence and retain genuine None/refusal. No virtual owner, inferred public refusal or model-serialized source substitute is authorized. A revised private diagnostic proposal and independent review precede application.

## Native diagnostic frame boundaries, Q-S961-INT-201

Actual independent F387 characterization protocol pass1 records D2. Its test insertion:22-24/:38 emits the first marker without a fresh physical line, while controller.py:127-138/:204 requires line-start markers under normal single-threaded pretty libtest output. INT adopts an explicit fresh-line boundary or separately qualified output channel, preserving exact row-set, duplicates, panic and begin/end rejection. Source correction is not actual carrier qualification or a product pass.

## Native diagnostic final first cause, Q-S961-INT-202

Actual independent F387 characterization protocol pass1 records D3 at controller.py:215. An unprotected final summary write can replace an already retained supervisor/classification/guard failure. INT adopts protected final summary persistence, the original exception object and saved trace first, later receipt failures supplemental, and authentic fallback diagnostic or propagation when summary persistence fails. A receipt fault prevents clean admission. Preserve raw logs and finite owned wait/resource custody. No invented success, source application, compiler or runtime grant follows this ruling.


## Approved terminal contract and genuine LOCAL edge, Q-S961-INT-199 adoption

Actual independent full F389 pass2 and separate bounded F388 LOCAL amendment review each return0defects,0smells,0nitpicks, report17570a5d. INT adopts the exact reviewed provider gate mechanism first, with all five HLD impacts before scoped/prefix verification, then registers F389-to-F388 and approves the dependent design. Q198/Q199 are closed as contracts. Both stories remain unclaimed, and F388 implementation, actual local evidence and integrated prefix completion remain pending. The global draft gate and every final native/Word/installed/schema/hash/resource/CI/SemVer/union/ledger gate remain intact. Approval is not completed provider capability.


## Control event path keyword collision, Q-S961-INT-203

Actual F375 Carrier5 full70 attempt481b35 exited1 on C01 before any variant qualified. Its retained wrapper edge cause is TypeError, log() got multiple values for argument path, at frozen support.py:76 called by edges.py:68/:111. Destination is already positional while the event also carries path metadata. The same forwarding surface includes pipeline.py:201 and the logging fixture at cases.py:905. INT adopts positional-only destination routing across actual logging forwarders, preserving event path data and operation behavior. Existing C01 supplies an actual source-bound discriminator. Keep the failed run, zero completed variants and actual cleanup evidence, then freeze a minimal successor for independent review before a new grant. No product regression, control PASS or build authority is inferred.

## Nonterminal heading observer composition, Q-S961-INT-204

F390 source closure finds a bounded required composition seam, not an executed regression. Exact donor D12/D13 retain Tail after the changed bookmarked heading. Real paired textbox projection reaches revision.rs:2792 with outside leaf observations, while F388 admits same-cell merges and F389's separate body/block helper admits only a physically terminal pair. INT adopts an F390-owned narrow Accept/Ids two-paragraph exception in the actual qualified body or inherited block context, first selected deletion mark and second selected insertion retained mark, no in-chain observations and whitespace-only supported gaps. Preserve generic, Reject, nontext, Field/raw/table and other scope guards. Actual nonempty preceding AND later source leaves, retained maps and negative in-chain/context cases must discriminate it. Later source siblings use their existing ordinary append shift, with no invented in-chain transport or cleared proof. The sole F390 draft owns concrete callables and actual future evidence, with provider decisions remaining explicit.


## Controller writer dual-fault sensitivity, Q-S961-INT-205

Actual independent F387 adverse-controls pass1 records D1. Its C3 variants select controller.record body and close faults separately, while C7 paired faults exercise a distinct derive writer. INT adopts explicit finite controller-record write or no-progress and fsync failures followed by a distinct actual post-close fault. Assert its first IO object/original traceback, later close object/trace, actual close disposition and refused admission. An earlier synthetic caller sentinel remains its separate primary, so inspect the nested writer identity as well. Current Source2 static source remains clean, these are missing control discriminators, not an observed controller defect.

## Unconditional adverse-control FD qualification, Q-S961-INT-206

Actual independent F387 adverse-controls pass1 records D2 at case_carrier.py:201. The FD-empty assertion after generator yield/finally is skipped by the very expected exceptions that C2-C7 catch outside the context. INT adopts unconditional complete owned-FD qualification after restoration/catching the negative outcome and before any satisfied result. Keep the earlier actual exception and traceback, with descriptor-qualification failures retained separately and fatal to control success. Never clear the map, fabricate a close or treat eventual process exit as explicit descriptor closure. Freeze and independently review a successor before any control grant.


## Instrumented helper admission drift, Q-S961-INT-207

Actual Carrier6 campaign session87558 ended1 at S17 after56 complete rows and142 completed variant calls. C32's66 calls passed, including its signal and descriptor controls. S17 wrong-code completed, then wrong-globals failed the authentic-original assertion. The raw frame proves function/code/qualname true, globals false, no delegation, but original_was_actual_installed_helper false. Frozen helper_edges.py:232-239 labels installation by code alone, so a same-code foreign-globals or foreign-qualname probe overwrites the carrier's genuine installed-handler pointer. The actual production RemoteNotice at source3/protocol.py:385-390 rejects those callers correctly. INT adopts the full actual function/code/globals/qualname predicate for instrumentation installation tracking across all callers. Preserve the original pointer for rejected temporary handlers, all probe isolation and genuine positive behavior. Freeze a minimal successor and obtain independent review and a fresh grant. Keep partial actual results attributed to Carrier6, no full70, Code4 or build credit.


## Exclusive-create race witness selection, Q-S961-INT-208

Actual Carrier7 campaign session15490 ended1 at S18 after57 complete rows and147 completed variant calls. S17 all admission variants passed. The S18 assertion at frozen cases.py:280 counts every os.open-return for first-fault.json as an exclusive-create success. Raw events retain one flags2817 create winner, one flags2817 FileExistsError loser and a later flags256 read-only open by the winner. The production race succeeded, but the carrier counts the later authenticated read as a second create. INT adopts flag-qualified exclusive-create event selection at this shared S18/S25 witness site, preserving all raw reads, exact winner/loser identity and required O_CREAT/O_EXCL semantics. Do not weaken two admitted senders, genuine atomic creation, first-writer custody or later read validation. Freeze a minimal successor for independent review and a fresh grant, retaining Carrier7 partial evidence without full70, Code4 or build credit.


## Approved heading contract and genuine LOCAL dependency

Actual independent full F390 contract pass1 d05f2ce1 and bounded F389 LOCAL provider amendment review f8598475 each return0defects,0smells,0nitpicks. INT adopts the exact reviewed provider gate first, then registers F390-to-F389 and approves the dependent sole plan. All local Native source/lifecycle/real observer cases, meaningful mutants, clean microscope, five HLD updates BEFORE scoped/preparation/prefix, structured handoff and integrated ancestor are required. F388 and F389 remain approved and unimplemented, with no LOCAL completion or claim authority. Global draft and every final public/native/Word/schema/hash/resource/CI/SemVer/union/ledger gate remain due.


## Group observer ownership qualification, Q-S961-INT-209

Actual Carrier8 campaign session37752 ended1 during S24 finished-owner adjudication after63 complete rows and164 completed variant calls. driver.py:65 reaches pipeline.py:27, which launches bare ps through the frozen compatibility helper. The helper rejects its identity as not owned. Raw group-observer-0.lease.json retains actual exit0, actually_waited, leaderReaped and groupGone, but phase unresolved, leaseReleaseSafe false and the original identity error. No raw identity tuple exists to infer a different identity cause. INT adopts a separately source-qualified bounded owned observation route with actual observer and ps child identities, finite waits, pipe/raw-snapshot custody and explicit later group-quiet proof. Reuse an existing concrete owned observer where its actual contract fits. Do not weaken helper identity checks, retry bare observers until lucky, invent a waited receipt or retroactively clean the intentionally unfinished S24 inner lease. Freeze and independently review any repair before a fresh grant. S24 remains failed and S25-S30 unreached for Carrier8, with no full70, Code4 or build acceptance.


## Diagnostic test module placement, Q-S961-INT-210

Actual F387 Source2 Native controller session87851 ended1. Check and build exited0, but exact libtest listing exited0 with zero tests. The compiler records unnameable_test_items at proposed comparison.rs:33663 and the probe function unused at33664. SOURCE-EDITS placed the appended test before the prior function closing brace rather than directly in the existing test module. INT adopts relocating only the diagnostic test insertion to the actual module scope, preserving every original statement and test-only observation hook. Retain the failed source, executable, raw diagnostics, zero listing and actual safe waits. A separately frozen source/protocol successor and independent review precede any application or execution. Same physical source-tree cache reuse may be proposed with explicit beforeimage/source/artifact proof and a new runtime, never Target sharing between trees or use of the old undiscoverable artifact as a positive. No Native comparison facts or F387 approval follow from the failed qualification.


## Resplit diagnostic module placement, Q-S961-INT-211

Actual independent F384 characterization protocol pass1 records D1 at comparison.rs.PROPOSED:33612-33613 and SOURCE-COVERAGE.md:27. The original existing test module closes at32969, while the chosen33538 insertion point belongs to a later free test function. Its required comparison::tests selector therefore has no matching module-level item. This is source inspection, not an executed F384 compiler/list failure. INT adopts exact actual-module insertion with complete original-source inverse and independently reviewed scope proof. Preserve all48 literal attempts and observations, obtain fresh review and grants before application. F387 Q210 supplies the separate actual diagnostic-discovery failure, never an F384 execution result.

## Diagnostic source application input binding, Q-S961-INT-212

Actual independent F384 characterization protocol pass1 records D2 at derive_snapshot.py:48-76. The application checks the manifest hash but reads mutually consistent proposed source, insertion, edits and identity without authenticating those member bytes against that manifest. The same inherited application pattern exists in F387 Source2. INT adopts one cached authenticated manifest, complete required-member authentication and consumption of those exact cached bytes before any Source mkdir or write. Add a coherent candidate/identity/edits drift negative retaining the original manifest and a valid-positive discriminator. No candidate reread may replace authenticated input. Existing actual F387 Source2 applied383 source bytes were separately verified against the frozen proposal, so no tamper or wrong-source execution is claimed. Source successors need independent binding/control review and actual admission before application, retaining all prior failures and protocol scope.


## Outcome admission callable-source schema, Q-S961-INT-213

Frozen F375 Code4 proposal1 has a source-only admission defect at controller.py:545. Its C32 path treats variant_callable_source as a map and calls get, while the actual frozen ROW-MAP records the string cases.py:535 and a separate variant_callables map. The proposal would raise AttributeError at C32. No Code4 qualification or candidate execution occurred. INT adopts explicit typed handling of the actual authenticated row-map schema, retaining the literal source declaration, exact per-variant callable map and complete174 dispatch correspondence. Reject malformed types and missing/mismatched mappings, with a discriminating valid C32 case and wrong-shape negative. Do not replace missing authority with empty defaults or weaken actual function/source binding. Preserve proposal1 and independently review a successor before controls or adoption. Carrier9 receipt changes and every actual full174/Code4/build gate remain pending.


## Outcome receipt manifest membership, Q-S961-INT-214

Actual independent F375 Code4 source pass1 records D2 at controller.py:319. A receipt reference supplies any admitted manifest hash, but qualification never proves that specific manifest contains the referenced path and complete row. Relabeling the reference to another admitted manifest is therefore not rejected, contrary to N12. INT adopts exact cited-manifest membership and full byte/stat row correspondence for every referenced input, with an actual mismatched-attribution negative beside a valid binding. A set of admitted hashes is not membership proof. Preserve proposal1 and require independent review and actual controls on its successor, without full174 or build credit.

## Quiet observer log correspondence, Q-S961-INT-215

Actual independent F375 Code4 source pass1 records D3 at controller.py:514-525. Qualification retains observer.raw_log but separately parses observed.observer_log without proving they name the same authenticated log/lease pair. Equal outcome booleans cannot bind different files. INT adopts exact observer identity, actual argv/cwd/wait, raw snapshot and lease or ordinary-child custody correspondence before accepting later quiet. Include a mismatched admitted-log negative and valid same-owner positive. Preserve all historical unsafe S24/S28 values and require synchronous before-dependent quiescence, not retrospective cleaning. Carrier9 ordinary-direct-child receipts need this same exact binding under their actual distinct shape. No control execution or admission result is claimed by this source finding.


## Ordinary observer cwd receipt composition, Q-S961-INT-216

Source9 independently closes Q209 as a source contract, but the subsequent Q215 exact log/custody admission requires an authentic cwd operand absent from its current ordinary observer receipt. pipeline.py:87-97 records argv/PID/wait/raw while actors.owned_launch records argv/PID without cwd. This is an unexecuted producer-to-admission composition gap, not a Source9 runtime failure or refutation of its clean Q209 review. INT adopts capturing the same actual cwd argument and owned directory identity used at the real Popen boundary, linked by actual PID/argv to its launch/custody/raw record. Distinguish requested Popen cwd from an in-child getcwd observation, do not fabricate the latter. Code4 must bind that authentic producer field rather than infer it from filenames or expected context. Preserve Source9 and its review, freeze the necessary bounded successor and independently review changed source before any campaign grant. No full174 or build acceptance follows.


## Diagnostic application ancestor binding, Q-S961-INT-217

Actual independent F387 Source3 protocol review records D1 at apply_same_tree.py:12-16 and45-50. Final-file lstat can accept a regular member reached through a symlink directory. The direct symlink-member control cannot distinguish this. INT adopts confined no-alias ancestor and descriptor binding for actual packet/source reads, preserving exact bytes and original read errors. Add nested-member/intermediate-directory-alias and valid nested controls before application. Preserve Source3 and all prior failures, with no Source/native execution result inferred.

## Diagnostic source traversal failure propagation, Q-S961-INT-218

Actual independent F387 Source3 protocol review records D2 at apply_same_tree.py:65-75. os.walk has no onerror, so an unreadable unmanifested subtree may be omitted while the found catalogue still equals the expected set. INT adopts exact traversal OSError propagation in both before and after source checks, with discriminating unreadable/injected traversal controls. No Source write may follow an incomplete precheck, and an incomplete final check cannot admit a partly changed tree. Preserve first cause, complete membership and partial evidence. Source3 remains unexecuted and needs an independently reviewed successor.

## Native controller bytecode custody, Q-S961-INT-219

Root observes two generated __pycache__ members beside Source2 helper scripts after the actual failed Native qualification, while its pre-control whole-packet authentication had only the declared61 payloads plus manifest. The outer controller environment omits PYTHONDONTWRITEBYTECODE and invokes the inner interpreter without -B, allowing helper cache writes. INT adopts explicit no-bytecode propagation at every actual Python controller boundary, strict packet membership/alias/error checks and retention of the generated caches as historical execution evidence outside active helper source directories. Preserve the exact actual Source2 applied383 bytes and failed listing, no tampering or wrong-source behavior is claimed. New controller scope and applicable controls require independent review before further Native authority.


## Controller bootstrap root alias boundary, Q-S961-INT-220

Actual independent F387 Source4 protocol review records D1 at controller.py:66-82 and input_binding_controls.py:52-61. Application reads now reject ancestor aliases, but the changed controller guard hashes/parses the manifest and walks PACKET without first rejecting PACKET itself or its ancestors. followlinks=False does not reject an aliased walk root. Controls bootstrap also reads its manifest before its member ancestor checks. No live alias or execution occurred. INT adopts one root-first no-alias boundary before every affected bootstrap descendant read, including grants, packet and source roots, with a complete consumer/callsite inventory and root/ancestor-alias negatives. Preserve exact bytes/descriptors/first errors and inherited supported behavior. Because this alias rule survived in another consumer after the first repair, Root escalates the full source-boundary map to an actual independent review agent before the next remediation. Preserve Source4 unchanged and do not count it as executed or qualified.


## Cargo configuration presence errors, Q-S961-INT-221

Actual independent F387 source-boundary escalation identifies a distinct source-only error-admission gap at Source4 controller.py:116-118. os.path.lexists converts lstat OSError to False, so an expected-absent config can pass while EACCES or EIO is suppressed and no hash read follows. INT adopts exact lstat presence handling where only FileNotFoundError establishes absence. Propagate every other original error object/trace before any child, with actual true-absent and injected sentinel-error controls. Apply the same error distinction to affected configuration/output presence consumers in the complete boundary inventory. This is not an observed hostile config or invalidation of the separately verified actual Source2 files. Root retains Source4 and the actual escalation report before next-source authoring, with no Native or final acceptance claim.


## Campaign outer tool wait representation, Q-S961-INT-222

Actual Source10 full70/174 completed with external tool session92274, launcher dbb4ae and final wait8062bc exit0. While preparing its honest Code4 inputs, the author finds controller.py:650 sends actual_campaign_outer_wait through the inner wait decoder at503-504. Its closed ordinary families at469 do not represent this external tool result, and the genuine runtime has no driver-level PID/group lease to substitute. INT adopts a narrowly typed external-tool-session wait ONLY at actual_campaign_outer_wait, binding the actual launcher/request/session/final tool response, real exit and independent Root resource adoption. Preserve all inner/row group and ordinary-child wait rules. Do not invent a PID, group lease, timeout flag or helper receipt, or relabel the tool result as an inner family. Add valid external-outer and mismatched/missing/session/error/inner-misuse controls. Preserve proposal3 and obtain independent source/control review before admission. No Code4 P1/build result is claimed.


## Native note text observation correction, Q-S961-INT-223

Actual independent F391 native design-fact review records D1 at BASELINE-PENDING-OBSERVATIONS.json:140 and SESSION.json:210 in the frozen private packet. Both documentary fields record two leading spaces, while the actual pending word/footnotes.xml qualified w:t nodes concatenate to one leading space. INT adopts preserving every frozen package and observation byte, with a separate source-bound erratum identifying the two superseded fields and exact corrected text. The extraction mechanism remains unverified. No binary mutation, native rerun, new library result or general grammar approval follows. The independently observed ordinary no-paragraph-mark input and finite native Accept All and Reject All effects remain valid. Preserve original author metadata privately and require bounded independent correction assessment before documentary closure.


## Diagnostic observer completion, Q-S961-INT-224

Actual independent F384 inheritance review records D1 at TEST-INSERTION.rs.txt:115-125 and151-165, with controller.py:453-460. Real package, revision-list, save or reopen observer errors are retained but status remains observed and the classifier can mark the entire characterization complete. A compare error itself is a valid observed operation outcome, but failed observers cannot prove complete destination/state evidence. INT adopts explicit success, error and unreached facts for each observer and an actual completeness predicate, preserving raw errors and independently attempted Accept/Reject destinations. Include discriminating observer-failure controls beside valid compare-error observations. Preserve Source2 unchanged and require independent successor review and actual controls before Native authority. No actual product or characterization result is inferred.

## Input control literal family dispatch, Q-S961-INT-225

Actual Root Source5 input45 campaign exits1 after38 completed cases and the archive-source-alias FD record. input_binding_controls.py:301 and371 use broad '-source-' membership before the archive family. That archive case therefore constructs a synthetic383-file source fixture and calls source_guard, rather than reaching copy_archive. Its actual error is null,397 recorded descriptors close, and the subsequent alias assertion fails. INT adopts explicit literal family routing for setup and invocation, with exact case-to-callable correspondence and preserved all45 ids. Preserve Source5 and the failed runtime unchanged, require independent actual assessment and a frozen independently reviewed successor before a new grant. This failure establishes neither archive alias acceptance nor Native behavior. Remaining cases are unexecuted and the campaign is not qualified.


## Ordinary note contract approval and summary correction, Q-S961-INT-226

Actual independent F391 full contract pass1 fc69921a records0defects,0smells and one repeated-return-summary nitpick at private revision2 plan line106. INT adopts the sole inline Result<(usize, bool)> summary correction, independently checked as the only changed plan bytes with0defects,0smells0nitpicks. Root approves the reviewed bounded M/N grammar, shared original-coordinate removal publication and actual-ordinary-removal-only retention contract under Q143. The finite new Root Word insertion is a design premise, never the unavailable contributor original or a native deletion result. All N06/N07/N08/N09/N10/N13/N14/N16, original F287/45A/14G/RC3 and final public/Word/schema/resource/hash/SemVer debts remain. F391 is approved and unclaimed, with no source/runtime/provider completion. Global draft gate still prevents implementation.


## Refreshed fault control timeout, Q-S961-INT-227

Actual Source6-bound controls4 run passes the four C1 framing controls, then C2-create reaches its60second carrier limit. The real carrier pid8624 is waited with exit-15 after one SIGTERM. Its helper records groupGone, leaderReaped and leaseReleaseSafe true with no cleanup errors, while actual_clean_wait is false because the run timed out. No C2 assertion result or FD qualification exists, and15 later cases are unreached. Runner run_controls.py:295 refuses admission and retains the first wait-qualification assertion. INT adopts independent terminal evidence assessment and diagnosis of the real setup, guard and profiling frontier before remediation. Preserve every frozen source/runtime/error byte, do not invent C2 outcomes or silently raise the budget. Any measured phase instrumentation or focused diagnostic must be separately reviewed and granted, retaining actual first errors, waits and FD obligations. Actual20, Source application and Native authority remain unqualified.


## Fallback session-group admission type, Q-S961-INT-228

Independent ledger eligibility review8c77498f identifies an honest type gap for actual C32 child53604. The original helper creates a new session at sprint_workflow.py:4749 through HelperEdges:139, and the focused child is the pinned sleep-only Python program at cases.py:977. Actual fallback wait and closed-pipe evidence exist, while the deliberately failed original lease retains pidNone. Code4 controller.py:404-413 requires a finished matching supervised lease, :423 requires an ordinary child not be a separate group owner, and :482 admits only the original supervised or two named historical closure kinds. INT adopts a distinct narrowly source-qualified session-group wait and closure representation, never an ordinary relabel or invented lease. Bind the real registered handle, actual argv/PID/wait/closed pipes and exact pass-through new-session/no-descendant source premise. Identity/closure inference must be labelled SOURCE-DERIVED, with independent proof and refusal if the closed domain is unproved. Preserve original error/lease records and S24/S28 rules, with a frozen independently reviewed schema successor and discriminating controls before adoption. Other source-derived thread/pipe facts and all Root declarations, actual negatives and P1 remain separate obligations.

## Observation payload relationship validation, Q-S961-INT-229

Independent F384 Source3 review identifies a shared consistency gap at controller.py:466-486. Raw revision strings such as Ok([]) can coexist with count999, a resolution Ok(1) can coexist with count999, and truncated Ok( prefixes satisfy prefix checks. Package-equality booleans are checked only by type and can contradict their retained before/after hashes. INT adopts structured bounded payloads from already captured Results, exact scalar resolution/raw/count and revision-cardinality correspondence, Boolean-to-hash equality and causal null validation at every common/destination boundary. Preserve honest false product equality as an observed outcome, not a failed carrier or desired true result. Add contradictory-count, truncated-raw and equality/hash controls, with no new getters or reads. Preserve Source3 and independently review the complete successor before any executable observer or Native qualification.


## Admission restoration failures remain fatal, Q-S961-INT-230

Independent F375 admission-controls source pass1 records D1 at context_adapter.py:295-316 and controls.py:207-230. An actual restoration failure is attached to expected E, while the qualifier can accept E and overlook the fatal finalizer. INT adopts a first-error owner with explicit fatal finalizer state checked before expected-negative admission. Source3 closes this source path only. Genuine fault controls, complete Root context and actual execution remain pending.


## Admission first-cause ownership across all validation, Q-S961-INT-231

Independent F375 admission-controls source pass1 identifies unprotected normal and P1 qualification/persistence that can replace an earlier error. Source3 repairs those paths, but pass2 retains the same finding at controls.py:262-281. Its meta-validation, read_bound at270, assertions and re-raise validation still bypass the shared CaseErrors owner. INT adopts protecting the entire stage under that owner, preserving the first actual error object and traceback with later fatal faults supplemental. Require genuine E plus restoration or qualification plus later meta-read/validation fault cases and no satisfied discriminator on fatal failure. Reuse Q231 for this continued invariant failure. Controls3 remains unexecuted and unchanged.


## Admission containing-record disk correspondence, Q-S961-INT-232

Independent F375 admission-controls source pass1 records D3 at context_adapter.py:447-480 and492-510. Mutating a bound file and in-memory factory record without persisting its containing record and manifest causes the full qualifier to stop at an earlier hash frontier. INT adopts explicit permitted disk materialization of the containing record and manifest before full qualification, retaining genuine original evidence and never manufacturing Root declarations. Source3 closes this source path only, with actual controls and Root context still pending.


## Captured diagnostic value correspondence, Q-S961-INT-233

Independent F384 characterization protocol pass4 records D1 at controller.py:483-488 and TEST-INSERTION.rs.txt:142 and233. Diagnostic location/message types and list length are checked, but their values need not match the already captured compare items and raw Result. INT adopts exact bounded per-item location/message and escaped raw correspondence using captured Results only. Require changed-single-field negatives and escaped/Unicode positives, without additional product calls. Source4 remains preserved and unexecuted.


## Diagnostic decoded-text coordinate correspondence, Q-S961-INT-234

Independent F384 characterization protocol pass4 records D2 at derive_snapshot.py:273-289 and SOURCE-EDITS.json:124-128. The application uses decoded UTF-8 character offsets, while the candidate carrier was assembled at byte offsets. Its actual decoded forward and inverse reconstruction fails before Source creation. INT adopts rebuilding a separate successor under the existing character-coordinate contract and proving both whole directions against the actual consumer. Do not weaken the inverse guard or repin misplaced bytes. No compilation, application or Native result follows.


## Diagnostic metadata exact JSON types, Q-S961-INT-235

Independent F384 characterization protocol pass4 records D3 at controller.py:541. Python equality accepts numeric0/1 and floating equivalents for Boolean metadata. INT adopts exact JSON type and value checks for all six metadata fields, with single-field numeric substitutes and valid Boolean controls. Preserve literal producer metadata and honest product outcomes. Source4 remains unexecuted and requires an independently reviewed successor.


## Source-qualified fact control semantic seam, Q-S961-INT-236

Independent F375 session-group control-frontiers pass1 identifies the historical immutable runtime manifest pin at controller.py:474 preceding the deep semantic checks at480-493, with authenticated reads at365-377. Coherent modified facts otherwise require either a new manifest rejected earlier or a counterfeit old identity. INT adopts one meaningful same-file post-read fact validator, used by the genuine production wrapper and an explicitly untrusted semantic unit consumer. Preserve every authentic read, source/runtime/Root/startup/current-consumer gate and their order in the wrapper. Partition all14 controls by actual frontier and retain genuine positive/startup refusal separately. Source7 is frozen for independent review, with no executable unit consumer, real Root context, control or P1 result yet.


## Native observer group containment, Q-S961-INT-237

Independent F387 native stack diagnostic pass1 records D1 at native_monitor.py:295-297,358-359,370-400 and436-464, with helper session creation at sprint_workflow.py:4749. Leader wait can suppress cleanup even when its group is not qualified absent, and helper ps/sample observers own separate groups. INT adopts containment over every exposed worker and observer group, separating leader reaping from group absence and retaining unresolved ownership without final success or lease release. Preserve actual first errors and partial evidence. No unknown signals, KILL, additional target signals or false finite-cleanup claims are permitted. Diagnostic7 remains unexecuted and needs an independently reviewed successor.


## Native observer deadline and signal ownership, Q-S961-INT-238

Independent F387 native stack diagnostic pass1 records D2 at native_monitor.py:372-378. An early exception can reach manual worker SIGTERM before its actual120second deadline, and fresh identity checks omit the required expected executable after an earlier mismatch. INT adopts remaining-budget wait and an actual monotonic deadline check before any permitted manual TERM. Require full fresh PID, birth, UID, PPID, PGID, executable and actual owned Popen provenance. Unproved identity means no signal and continued containment. The authentic helper retains sole target wait ownership and its original60second budget. No sampler or ABI execution has occurred.


## Observed final fallback group closure, Q-S961-INT-228 follow-up

A separate independent read-only fact investigation finds the historical managed-startup premise unavailable. Isolated Python still permits global site hooks, and current absence cannot establish launch-time absence. INT adopts a distinct observed-final-known-group closure contract for a separately reviewed successor, preserving the strict inferential kind rather than waiving its missing premise. The authentic original Root full ps snapshot SHA d98ae1ec9b6ac9857a1eca51ae00836b2bd1e16b2feee152fd6b70345b970a8d has897 strictly parsed rows and no PID or PGID53604. Its old indexes omit53604 and remain unchanged. Bind the actual registered Popen/start_new_session identity, source-derived PGID, original fallback wait/closed pipes and the original safe observer/raw/full-row/manifest/Root provenance to a new narrow derived view. This proves only absence of the entire known group at that later final observation boundary. It supplies no earlier closure, historical direct PGID observation, no-descendant premise or global inventory. Preserve the original lease pidNone, S24/S28 synchronous boundaries and every existing Root/control gate. Source7 remains source-reviewed and unchanged. Source8, its independent review, actual controls and genuine Root admission/P1 are still pending. No new OS observation or source acceptance follows.


## Observer file-object closure across retries, Q-S961-INT-237 follow-up

Independent native diagnostic pass2 28ee0213 retains one continued Q237 defect at native_monitor.py:273,289-295,464-482. A failed earlier group-observer file-object close is retained in its traceback, but a later qualified group census can permit the thread to return because the final barrier covers only os.open-owned descriptors and the separate worker log. INT adopts a shared registry and actual closure disposition for every parent observer file object across all attempts. Final release requires each actual resource closure, with the first error and all partial evidence retained. Require a genuine first group-log-close failure followed by later successful census discriminator. Q238 deadline and ownership repair is source-closed only. Diagnostic8 and its24 control requirements remain unexecuted. Preserve the frozen packet and report, then remediate in a distinct normal phase and obtain independent review.


## Observed-final control applicability, Q-S961-INT-228 follow-up

INT adopts the explicit Source8 control disposition for the proposed actual C32 observed-final branch. Its required authentic full-wrapper positive is a distinct NQ228F-VALID with genuine Root context. Preserve all14 old IDs and history. The old inferential NQ228-VALID full positive remains INELIGIBLE and UNEXECUTED for this actual branch, never passed or startup-qualified. Its valid semantic companion stays unit-only. Genuine missing or wrong-kind historical-premise refusal remains mandatory, and the old wrapper stays strict. Count applicable observed-final positives, genuine refusals and semantic unit cases separately. Do not claim all old full controls passed or convert unavailable historical evidence into success. Independent contract review and actual applicable controls/P1 remain required.


## Fresh signal-boundary discriminator, Q-S961-INT-239

Independent F387 observer-controls source pass1 a3e4a5e9 records D1 at carrier.py:103-105 and131-136. O11 injects wrong executable during initial identity admission while its fake wait excludes the live-worker deadline schedule. It therefore does not reach the promised fresh elapsed-deadline signal refusal. INT adopts valid initial custody and a live worker through the actual120second unit-clock boundary, with wrong executable only at the genuine fresh signal check. Assert the reached phase, identity call and no signal. Audit every other phase-sensitive discriminator, without relabelling unit fixtures as real OS observations.


## Later custody error retention discriminator, Q-S961-INT-240

Independent F387 observer-controls source pass1 a3e4a5e9 records D2 at carrier.py:240-265 and283. O14/O19 raise early E and later custody R but assert only E and its origin, so discarding R can pass. INT adopts a genuine scoped witness of the actual keep-call R identity and traceback origin plus the exact existing source-produced actual_errors supplemental phase, type, message and trace in WORKER-RESULT. Dropping the later entry must fail. Do not invent a raw exception JSON field, rewrite the source callable or fabricate an observer receipt.


## OS-tier complete file-resource disposition, Q-S961-INT-241

Independent F387 observer-controls source pass1 a3e4a5e9 records D3 at carrier.py:339,372-373 and386-390. The actual OS-tier sample file object is outside both file registries, and final result persistence can create a close failure after the resource barrier. Either path can release a resource owner with closure still unqualified. INT adopts registry and actual closure disposition for every OS-tier file object and real-record descriptor across all operations and final persistence. Re-enter containment whenever any closure remains unknown, preserving original first errors and partial evidence. This is a distinct carrier consumer related to native monitor Q237. Original source1 stays unchanged and all actual OS permissions remain denied.


## Observer carrier first error before persistence, Q-S961-INT-242

Independent F387 observer-controls source pass1 a3e4a5e9 records D4 at carrier.py:425-436 and445. A genuine unit error E and saved traceback remain local until after required result persistence. If that persistence raises later F, the campaign owner records F as first and loses E. INT adopts ownership of actual E and its traceback before every required result, document, validation or persistence stage, with later F supplemental and fatal. Require genuine E plus real-record write and close fault discriminators, including the historical RED baseline path. This is a distinct observer-carrier consumer of the first-cause invariant previously exposed by Q231. Preserve source1 and obtain independent successor review before any unit grant.


## Authenticated helper import dependency, Q-S961-INT-243

Independent F387 observer-controls source pass2 8e77f42f records a new dependency gap at ADMIT.py:74 and84, carrier.py:625 and helper sprint_workflow.py:60-63. The preloader authenticates only helper bytes while genuine helper execution imports prose_check. A fresh isolated entry has neither an admitted dependency nor a protected cached module. This is a source-derived prerequisite failure, not an observed run. INT adopts exact Source6 prose member/full-row/hash admission and cached loading before helper imports, absence of ambient modules, protected identity-aware module restoration and fresh isolated valid/missing/drift controls. Preserve source2 and require independent successor review before execution.


## Formatter exact environment applicability, Q-S961-INT-244

Root actual formatter attempt3d96e3 exits0 but uses a smaller clean environment than the reviewed BUILD-PROTOCOL.json specifies. Root preserves its grant, actual request/response and raw output as UNADOPTED and issues a separate exact-environment run grant against the same verified new executable. Actual46b24d exits0 under the exact reviewed environment and yields39 length/hex frames,6groups/7items and empty stderr. Byte-identical first/second output does not waive the initial deviation. INT adopts independent runtime assessment before finite formatter-fact adoption. No rdocx module, compare, Error Debug, Source5 projection,48attempt or story Native acceptance follows.


## Genuine final known-group declaration and joined ledger, Q-S961-INT-228 follow-up

Root metadata-only assembly545928 issues actual41-key declarationc3cb02ed with acyclic genuine manifest anchors and immutable original8Root records/view. Actual independent proof review3da31832 records0defects0smells0nitpicks for finite final-group53604 facts only. Independent joined-ledger2 reviewcafd3d7f records0defects0smells0nitpicks for174contexts/2490 exposed resources and the explicit source-derived terminal/pipe facts. Both are bounded evidence, with broader producer/source/per-variant/final Root declarations and an executable control context still missing. No Code4 controls/P1/build authority, old index/lease rewrite, historical startup, earlier closure or global process completeness is supplied.


## Complete unit operand source binding, Q-S961-INT-245

Independent F375 admission-controls source pass3 eb9dd678 records D1 at context_adapter.py:265-273. The adapter authenticates only the supplied nonempty unit_fact_sources subset, leaving other helper operands unbound despite the promised original-fact correspondence. INT adopts exact literal key sets for each actual frozen consumer: lease/child/actual_wait/original for session facts and observation/view with actual raw references for final facts. Bind callable operands explicitly while expected context and argv remain fixed constants. Refuse missing, extra or mismatched original bindings before mutation or invocation, with valid complete and discriminating omission/extra/mismatch controls. This is source-only, no actual control failure is claimed.


## Setup descriptor audit completeness, Q-S961-INT-246

Independent F375 admission-controls source pass3 eb9dd678 records D2 at controls.py:268 and context_adapter.py:247-306,494,570,626. prepare_case and its direct-unit/general pre-alias IO omit the existing concrete CaseErrors audit. A real setup close failure can leave an actual descriptor outside both qualified maps, allowing an empty carrier FD roster despite an unqualified open resource. INT adopts passing the same case audit through every setup/unit_input/prepare/pre-alias read and write, retaining descriptor registration and actual same-descriptor close history on all paths. Cover genuine early read/write/close faults and never clear a map or substitute process exit for closure. Existing candidate-interval FD evidence remains valid. Q231 first-cause source closure does not close this separate setup-resource gap.


## Historical reaped S28 leader typing, Q-S961-INT-247

Genuine Source8 context assembly identifies a distinct typed-wait eligibility gap for S28 group leader55622. Its original lease records actually_waited and leaderReaped true while groupGone and leaseReleaseSafe remain false. Source8 proposed/source3/controller.py:457-479 refuses unsafe supervised waits and separately requires an ordinary child not be a group owner. The existing S28 bounded-member-nonchild exception correctly describes55624, not the reaped group leader. INT adopts a new tightly scoped historical reaped-but-unsafe S28 group-leader wait kind, bound to exact Source10/runtime/S28/PID/actual returned-wait/status/original unsafe records and the existing synchronous later S28 quiet boundary. Do not relabel it safe, ordinary or nonchild, repair old flags, duplicate census consumption or add a lifetime waiver. Preserve the detected draft author correction and leave the current typed wait missing. A separate schema successor, independent contract/source review, new discriminating controls and any current-consumer Root proof refresh are required. This is a source/data eligibility finding, not an observed run failure or invalidation of the distinct53604 Source8 source review.


## Exact quiet-observation reference binding, Q-S961-INT-248

Independent F375 context-data pass1 bcbf1bde records all179 quiet projections with incorrect typed families or exact receipt pointers. The2 S24 entries use actor-child-custody and177 S28 entries substitute equal-value status/launch pointers for the original same group-observer receipt. INT adopts correcting every family and exact original reference, retaining generic corroboration and original history. Data4 is a proposal only until independent review. No source execution, Root authority, outcome adoption or P1 follows.


## Complete candidate supplemental allowance, Q-S961-INT-249

Independent F384 controls source pass1 6228c9e6 records a parent allowance gap at run_controls.py:702-719 and1053. Expected first E and planned supplemental F can hide an unrelated later G attached to the actual candidate error. INT adopts exact per-case object, phase, origin and occurrence allowances across every candidate channel, preserving all evidence and refusing foreign failures before admission. Add genuine E/F/G refusal and G-free companions. The explicit UNIT fault-composition seam cannot claim natural production order or full main-loader coverage. Controls2 remains unexecuted pending independent review and genuine Root admission.


## Failed dependency child admission allowance, Q-S961-INT-250

Independent F387 observer-controls source pass4 f619c992 records D1 at carrier.py:852-879 and985-992, ADMIT.py:230-232 and392-412. An expected failed child with original E and planned F can retain an unrelated required result fsync G, exit1, and still pass the parent superset check. INT adopts exact expected failed-child stage, provenance and occurrence allowance, rejecting all unrelated later errors while preserving custody. Require real E/F/G record, fsync and close refusal discriminators and E/F-only positive. This new parent consumer is distinct from the source-closed Q242 child first/fatal owner. No actual fsync failure or control execution is claimed.


## Truthful failed-child initial module observation, Q-S961-INT-251

Independent F387 observer-controls source pass4 f619c992 records D2 at ADMIT.py:382-393. A failed initial prose_check absence assertion can still publish fresh_initial_prose_absent true. INT adopts recording the actual state before assertion, false for observed presence and explicit unobserved for an unreached check, in both normal and failure custody. Add initial-present refusal and unreached-check discriminators. This is a source finding, not an observed ambient module. Preserve source4 and require independent successor review before any execution grant.


## Exact declared control coverage, Q-S961-INT-252

Independent F375 controls5 source pass4 90439f54 records D2 at CASES.json:4386-4454 and4551-4573 against Source9 Q247-CONTROL-MATRIX9.json:55,62,97. Required actual_wait.returned, child and lease status, and identity/closure reference mutations are omitted despite literal parent IDs being present. The member-wait recipe substitutes an earlier history guard for the promised named-roster discriminator. INT adopts exact discriminating recipes and frontiers for every declared axis, retaining the narrower history test separately. Missing genuine55624 wait evidence cannot be fabricated. Keep any unreachable deep target explicitly BLOCKED and propose a separately reviewed meaningful semantic discriminator or contract disposition. No prior ID coverage or earlier missing-proof refusal supplies the omitted control. All controls remain unexecuted and require genuine admitted context.

## Continued exact input and quiet-reference findings

F375 controls5 review90439f54 retains Q245 for the auxiliary C32 dispatch oracle. context_adapter.py:253-279 binds only planned while controls.py:102-109 reads dispatch_reference using its supplied row without exact original manifest/member provenance. INT adopts the same strict source/full-row/cited-manifest binding before output, edit or invocation, with omission/foreign/mismatch controls. Q246 setup descriptor coverage is source-closed only. Context4 independent data reviewa9ea7ef5 authenticates corrected179quiet projections but retains Q248 in Source9 controller.py:836-853. The child-custody reference correctly selects /owned_children/0 while its call requires an empty pointer. INT adopts a minimal explicit child-pointer comparison, retaining root-pointer rules and exact bindings. Source10 and controls6 are separate unexecuted successors, with fresh current-consumer Root proof and broader authority still missing.


## Exact initial fixture slot ownership, Q-S961-INT-253

Independent F387 observer-controls source pass5 3560915f records a new D1 at ADMIT.py:479-495 and carrier.py:956. The initial-present fixture uses defaulting sys.modules.get and treats a present None slot as absent. It overwrites that foreign slot, later deletes its fixture, then reports restoration because get again returns None. INT adopts explicit absent-versus-present identity, refusing every foreign preexisting slot before fixture creation and preserving exact membership/value on restoration. Add a controlled preexisting-None refusal and retain the genuine absent-key companion. This is a source counterexample, not an observed fresh process state. Q250 exact parent/terminal allowance and Q251 truthful observed/unobserved facts are source-closed only. Preserve source5 and require independently reviewed successor before any grant.


## Admitted-byte child loader interface, Q-S961-INT-254

Independent Root F384 initial-loader contract pass1 18c9c91a records a source/interface conflict at PRELAUNCH-ADMISSION.json:26, run_controls.py:357,389-395,840,1120-1134 and case_worker.py:300-308. Cached-consumption is required before every first entry loader, while existing real child argv asks Python to reopen a script path. Later cached imports do not resolve that first load. INT adopts a separately reviewed finite admitted-byte child bootstrap route and genuine Root literal prelauncher. Exact actual argv/cwd/environment/request/lease must remain truthful, with nominal sys.argv explicitly logical and no hidden Popen rewriting. Preserve actual no-B refusal before child private-data/helper reads, bounded payload/argv, first-error and physical-resource custody. This finding does not undo Q249 source closure or claim an attempted campaign. Source3/interface, Root utility, independent review, actual grant and348 controls remain pending.


Q253 continued consumer inventory: Native5 carrier.py:107-109 also uses defaulting get in the registered worker-alias restoration callback, silently accepting a foreign present None slot. INT adopts the same membership-sensitive unknown-identity refusal and an actual callback/ConsumerScope discriminator with an explicitly owned outer None fixture. This is one extra unit/infrastructure scope, not a fabricated dependency-child or startup observation. Preserve exact original alias cleanup, real absence and all first/fatal errors. Native6 remains an unfrozen author proposal, no runtime or source closure claimed.


Q252 bounded contract review: actual independent Source11 named-coverage design pass1 9e8da2e0 records0defects0smells0nitpicks for the proposed same-file semantic guard plus mutation helper and explicit untrusted facts unit. INT adopts this bounded tool design. Production keeps validated waits and reference authentication before the helper, both variant/final rosters use it, and the current applicable semantic requirement has a distinct ID. Original deep missing-wait domain and narrower history refusal remain explicit historical/blocked scopes. Source11 implementation, independent source review, controls7, current-consumer Root proof/context and actual controls/P1 remain separate missing obligations. No existing BLOCKED target is marked passed.


## Latest bounded source and data checkpoint

Actual independent Native6 review ae7ce9e2 records0defects0smells0nitpicks and source-closes Q253 across both module-slot consumers. All54 proposed records remain unexecuted and trusted initial admission/grant remains missing. Actual Source11 source review85b6912a records0defects0smells0nitpicks for the reviewed named-coverage helper, real callers and explicit applicability change. Its current-consumer Root proof and controls7 remain missing or in preparation. Controls6 independent source reviewfde419c0 is clean, with its required deep target still BLOCKED and P1 forbidden. Data5 review83e44fb0 is a valid incomplete documentary checkpoint for Source10/proof3 only, with v3 unadmitted and all broader Root/seed/outcome/negative/P1 authority missing. These reviews supply no actual control execution, product completion or final sprint acceptance.


## Current alias exclusion roots, Q-S961-INT-255

Independent controls7 source reviewcc3c3f9b records D1 at context_adapter.py:391-394 and controls.py:310. The common alias guard excludes predecessor controls6 and schemaSource10 roots while current loaders use controls7 and Source11. A current CASES.json or source MANIFEST.json nominal can pass the stated root guard when its actual row and finite allowlist are supplied. INT adopts binding exclusions to the actual current control/source roots, preserving any required historical exclusions, auditing every alias consumer and retarget, and authentic current-control/current-source refusal companions versus a legitimate receipt/member positive. The named-helper units already allow no aliases. This is a source-domain counterexample, not actual alias execution or a forged Root context. Preserve controls7 and obtain independent successor review. All controls, current Root proof/seed/grant and P1 remain missing.

## F354 sole draft reconciliation

Actual independent documentary review40383436 records0defects0smells0nitpicks for adopting proposalc31a6155 into the sole F354 DRAFT. F342 is genuinely LOCALdone, existing lower compose_sources is distinguished from proposed Native private final-bound helpers and pub(crate) scanner reuse, and generated append/replacement consumers remain separate from generic imported producers. All acceptance/test/HLD/risk/hash/decision sections and hard R1-R4 representative constructor/map/ordinary/scoped/endnote/error/copy evidence blockers remain. This is a draft correction only, with no prototype execution or design approval.


## Buildable baseline design-probe recipe, Q-S961-INT-256

Independent F349 prototype review33b5c801 records D1 at EXECUTION-RECIPE.md:8-10 and proposed HTML lib.rs:356,364,382,400. The Base phase applies proposed tests that call the new prepare_field_display helper while retaining Base production where that helper does not exist. All-target checking therefore encounters setup compilation failure before semantic body RED. INT adopts an explicit baseline-compatible test-only application and import map using existing production APIs, with semantic public/lower RED assertions retained and new-helper preparation/counter tests explicitly GREEN-only. A selector or ignore attribute cannot repair unavailable compiled symbols. Keep exact phase/source/test artifacts and do not install repaired production in Base or claim compile failure as body RED. The representative prototype remains unexecuted and full A1-A7/resource/reader/consumer closure remains pending. Observed bounded metadata checks are separate from the original difflib utility's unobserved terminal receipt.


## Tracked component stream closure, Q-S961-INT-257

Independent controls8 review72be0bd8 records D1 at controls.py:589-600 and context_adapter.py:550-559. Direct close delegates to the underlying stream and bypasses the actual tracked context-manager exit, leaving its ticket active despite a kernel close. Required qualification then records a fatal remaining descriptor. INT adopts the actual tracked closure protocol, retaining body E before any close/restoration F, genuine same-ticket close receipts and all fatal errors. Never clear the roster or set a closed flag to manufacture success. The mandatory positive remains unexecuted, not passed.


## Discriminating component redirection witness, Q-S961-INT-258

Independent controls8 review72be0bd8 records D2 at controls.py:567,605-608. Byte-identical replacement content and open/close counts cannot distinguish an actual replacement read from a nominal-path bypass. INT adopts an exact actual ticket/event/descriptor physical-identity join to the owned replacement, with a genuine no-redirection negative or physical mutant that the same assertion rejects. Keep controlled replacement provenance and all actual IO/resource/error evidence. Equal bytes or path labels alone are insufficient, and no production Root seal or source adoption is fabricated.


F349 proposal2 independent reviewf2356d73 records0defects0smells0nitpicks and source-closes Q256. BASE production stays exact with three existing-API semantic tests, GREEN retains the same bodies plus separate preparation/counter tests, and bounded beforeimage/application-map checks are observed. Actual type checking, positive test discovery, body RED/GREEN, readers, mutants, complete resource/consumer closure and all A1-A7 approval gates remain unperformed. No Source or Target was created and the sole plan remains DRAFT.


Controls9 independent reviewff382cf7 records0defects0smells0nitpicks and source-closes Q257/Q258 through the actual tracked context-manager close and shared physical-redirection witness, including a genuine no-redirection negative. All278 authored records remain unexecuted, Source11 current proof and compatible v2 seed remain missing, and v3 admission/P1 are not supplied. This source review does not satisfy actual IO/control or product acceptance.


## GitHub intake refresh, 2026-11-18

Read-only GitHub refresh at06:48:44UTC found11open issues and6open PRs, with no new or changed IDs, acceptance bodies, titles, states, timestamps or PR heads/bases against the previous refresh. The all-state recent issue query returned0 and the all-PR query retained237rows. Independent mapping audit confirmed all87adopted intake rows still have dispositions. Existing exclusions264,281,377 and381parked in S97 remain. Current issue and PR scope is already folded into S96.1. The private snapshot is /private/tmp/s961-github-livecheck-20261118-1. No donor acceptance claim, remote update or new story follows an unchanged intake.

## Native6 initial process environment, Q-S961-INT-259

Actual independent admission review48b3eb77 records D1 at ROOT-INITIAL-LITERAL.py:23/:388/:393 in /private/tmp/s961-f387-root-initial-literal-proposal1. The declared four-key launch environment differs from the actual interpreter environment by one observed platform key. Actual Root file-only admission0ee43b exited2 before any owned FD opened, with empty stdout and its original fatal assertion retained. No candidate or control executed and all54Native6records remain unperformed. The diagnostic establishes the actual mismatch without identifying the component that introduced it.

INT registers this F387 remediation in S96.1 and adopts the independent recommendation. Preserve exact launch values and separately bind the complete actual interpreter environment through a fresh Root observation and private full-value reference. Permit only the finite named observed key, refuse missing, changed or unknown values, and retain root-first directory checks before reading prelaunch inputs. Preserve failed evidence, source/interpreter/argv/resource/error checks and the separate IO-only admission, actual adoption and new execution-grant boundaries. Personal runtime values stay private. A preserved source successor and independent source review precede a new actual attempt. No design status, provider completion or final gate changes.


F375 current Source11 finite Root proof4 was actually issued18ba73exit0 after reauthenticating the same17original reference files and897final raw records. Independent metadata review595950fc records0defects0smells0nitpicks. Only the current controller and exact independent source-review bindings change from proof3. The original final-only known-group scope remains, with no new OS observation, global inventory, earlier closure, broader Code4 adoption, compatible v2 seed, controls, P1 or build authority. All other required evidence remains pending.


## F349 exact lower test selectors, Q-S961-INT-260

Normal INT inspection found the unfinished representative runner used tests:: for lower exact selectors at runner.py:17/:20/:21. Actual crates/rdocx-oxml/src/lib.rs:29 declares pub mod text, and the admitted lower text.rs:31803 declares its tests module. The correct complete lower names begin text::tests::. The erroneous unfrozen beforeimage is retained at /private/tmp/s961-f349-root-runner-proposal1/AUTHOR-INITIAL-Q260-RUNNER.py.txt, SHA401ed403c080db7c47163b83e9ac2a76078bcd8e4cec2404e203cd1911669cd4. This is a source counterexample, not an observed failed discovery or body RED.

INT registers the F349 runner remediation in S96.1 and adopts explicit lower module qualification for the common test and both visibility controls. HTML crate-root tests:: names and top-level Native regression names stay separate. The normal author corrected the selectors before freeze and retained the beforeimage. Require actual positive discovery of exactly one named test from each bound artifact before executing its body. Zero matches, setup or compile failure never qualify as semantic RED. Independent runner source review and all actual Source/Target/application/check/build/list/body observations remain pending.


Native6 literal2 independent source reviewe29cd66b records0defects0smells0nitpicks and source-closes Q259. Actual Root environment observation2cd74b and file-only admission604526/session39779/final8168deexit0 succeeded. Actual independent admission review58f09337 confirms the complete finite input/close/stdout/stderr/tool evidence. Root separately adopted that finite admission and issued the new control-only grant at a6254f, then launched the Native6 campaign2b9a05/session82669. The campaign is in progress with no adopted control results at this checkpoint. ABI/OS/sample/C2/full20/product/provider and final sprint acceptance remain pending.

The new finite F375 named-unit v2 metadata proposal4704ebfc has actual independent data reviewa024bb320defects0smells0nitpicks for its eight exact inputs, four manifests and ten ordered semantic-only cases. This closes only the new-data compatibility question. The worker-authored templates issue no Root context/proof/grant, loader admission or actual controls. The wider276applicable controls, separate real guard mutants, negative proof, P1 and build remain unperformed.


## Native observer worker dependency bootstrap, Q-S961-INT-261

Normal INT source inspection confirms an unresolved actual-worker dependency at /private/tmp/s961-f387-characterization-controls-proposal9/native_monitor.py:550-551. The fresh isolated worker executes the cached Source6 helper directly, while that helper imports prose_check at before/scripts/sprint_workflow.py:60-63. Native9 startup does not establish the exact admitted prose module context before that import. It can fail or consume an ambient dependency. This is a source-visible bootstrap gap, not an observed worker failure or an explanation of the retained C2 timeout.

INT registers this F387 tooling remediation in S96.1 and adopts a preserved Native successor that binds the exact Source6 helper and prose bytes and establishes genuine module ownership before helper execution. Keep the first error and saved traceback, all later fatal restoration/read/close errors, exact slot membership and actual qualified FD/resource records. Do not mutate sys.path to borrow an ambient dependency or rewrite helper functions. The worker and a genuine fresh isolated dependency control must exercise the same substantive bootstrap. Preserve original Native9 bytes and independent review limits. Current Native6 unit results and the ordinary OS fixture cannot qualify this unexecuted worker path. Fresh independent source review, actual positive/negative bootstrap observations and the separate ABI/OS/sample/C2 gates remain required.


Actual Native6 runtime reviewaeac11fa records0defects0smells0nitpicks after joining every54primary raw outputs, actual15child waits and their error/resource histories, final literal close evidence and exact outer tool exit0. Root separately adopted those bounded results at fb08ad, declaratione85d7bb7. The actual27requirements include28UNIT variants, plus one native8RED baseline,11infrastructure cases and15ordinary children. Q259 is closed within its finite environment/admission/control scope. This qualifies neither the real Native9worker with Q261 nor ABI/OS/sample/C2/full20/Native/product/provider or final sprint gates. Native10 source work remains unqualified, and all110formal feature states are unchanged.


## Complete native worker error publication, Q-S961-INT-262

Independent Native10 review2c70a47a records D1 at native_monitor.py:815-832 in /private/tmp/s961-f387-characterization-controls-proposal10. Representation error R and later required-result error G overwrite the same singular supplemental field, and unprotected FD-facts construction can unwind over original E. INT registers the F387 remediation in S96.1 and adopts one complete first-error/saved-trace owner with append-only actual later objects/origins across representation, resource facts, record/write/close and final rethrow. Require actual worker-publication E+R+G and E+FD-facts-F discriminators with truthful fault seams. Class-close-only cases do not qualify this caller. This is a static source finding, not an observed runtime failure or current source approval.

## Returned native descriptor custody, Q-S961-INT-263

The same independent review records D2 at native_monitor.py:57-61/:151/:373-381/:823. A real os.open return precedes unprotected enrollment, while the reader's try/finally begins only after owned_open returns. A registration error can leave a real handle outside the map and bypass empty-map containment. INT registers the F387 remediation in S96.1 and adopts protected custody of the actual returned handle before fallible bookkeeping, genuine same-handle closure on failed enrollment, original E/trace plus fatal later close errors, and explicit containment for unknown ownership. Add independently scoped real-return/registration/close discriminators. Never infer a closed resource from an empty registry or process exit. No actual OOM or leak is claimed.

## Runner first and later error custody, Q-S961-INT-264

Independent F349 runner review07e8c9c1 records D1 at ROOT-BOOTSTRAP.py.txt:39-44, loader.py:42-49 and runner.py:99-103/:194-201 in /private/tmp/s961-f349-root-runner-proposal1. Later close objects/traces are replaced by string notes or captured only after fallible formatting, which can discard both the close error and a further formatter error. INT registers the F349 remediation in S96.1 and adopts one concrete complete first/later owner policy across bootstrap, loader reads/final qualification and runner writes/archive closes. Capture actual objects, saved origins and phases before descriptive work, make descriptive errors additional fatal events and preserve real same-resource disposition. Require discriminating E+close-R+formatter-G, first-close-only and healthy closure controls. Actual sensitivities, executor/transport and all prototype execution remain pending.

## Current runner request and artifact binding, Q-S961-INT-265

The same F349 review records D2 at runner.py:273-275/:285-334. Completion admission trusts a supplied ticket without checking its phase/key/prototype/test or recomputing the current command, allowing a coherent preserved BASE guard observation to be relabelled GREEN under admitted rows. INT registers the F349 remediation in S96.1 and adopts exact current-phase/key/prototype/test, artifact, argv/cwd/environment, output and bounded request joins before accepting completion or parsing results. Preserve genuine original authorization and controller-terminal ordering. Require current positives plus stale BASE, wrong-key/test/output and old-artifact negatives that retain genuine historical proof bytes. Earlier hash/setup failures do not reach the intended relational guard. No such copied observation or runtime was executed in this review.


## Initial-loader body error before cleanup, Q-S961-INT-266

Independent F375 initial-loader reviewf8c6fae7 records D1 at ROOT-INITIAL-LITERAL.py:295-304/:325-337 in /private/tmp/s961-f375-named-unit-root-loader-proposal1. Nested inventory and receipt bodies can raise E, then their inner cleanup records close R before the outer catch acquires E. INT registers the S96.1 F375 remediation with inherited F387-loader followthrough and adopts immediate actual E/saved-trace custody at each fallible body before any close or final qualification, retaining R and all later fatal events. Apply the invariant to every nested owner boundary and add genuine directory-body-E/close-R and receipt-body-E/close-R discriminators under honest scopes. Never rewrite frozen Native6 history or relabel its healthy finite observations as adverse-control proof. No source or runtime approval follows this failed review.


F349 runner2 independent review6a1a550e records0defects0smells0nitpicks and source-closes Q264/Q265. The shared owner and current request/artifact relations are source-qualified only. All staged20sensitivities, concrete external producer/transport, actual Root bootstrap/config/leases/grants and every Source/Target/compiler/BASE/GREEN observation remain missing or unperformed. The feature plan stays DRAFT/pending with all A1-A7 and final debts intact.

Native11 independent reviewe809ab46 records one continued Q262defect and0smells0nitpicks. Required record cleanup at native_monitor.py:424 omits its worker owner, while close_input:256 creates a local owner that can contain before returning the original worker E/R. Capture:65 and transfers:70/:74 also drop later occurrences by exception-object identity. INT retains Q262 and adopts shared ownership through every finalizer plus occurrence-aware event capture/transfer preserving original first trace and later same-object origins/phases. Require actual finalizer and E-alias-later discriminators. This is the first failed Q262repair, with the next failed repair requiring the workflow's design/reviewer escalation. Q263 is source-closed only. All17new controls, affected27requirements/28variants, ABI/OS/C2 and actual runtime authority remain unqualified.


The repeated read-only GitHub refresh at08:58:58UTC on2026-11-18 is byte-identical to the earlier snapshot across open issues, open PRs, recent all-state issues and all237PRs. Current scope remains11open issues and6open PRs with all87adopted acceptance rows mapped. No new issue, changed acceptance, changed PR head or remote mutation occurred. Existing exclusions and S97parking remain unchanged.


## Initial-loader error occurrence publication, Q-S961-INT-267

Fresh independent review25866b59 records D1 at ROOT-INITIAL-LITERAL.py:73/:85-86/:111/:605 in /private/tmp/s961-f375-named-unit-root-loader-proposal2. Capture retains occurrences, but failure and containment publication filter every event whose exception object equals the first object. Later same-object origins/phases disappear even though they remain live in the owner. INT registers the S96.1 F375 remediation with inherited F387 initial-loader followthrough and adopts publication of every actual capture occurrence in order, preserving the original first object/origin separately. Never deduplicate by object identity, tuple or description. Require repeated same-object nested/cleanup occurrence discriminators beside distinct E/R/R2 and healthy closure controls, with truthful scope and later-fatal behavior. Q266 ordering is source-closed only. This new static finding does not relabel historical healthy Native6 admission or54bounded outcomes, and all23sensitivities/authority/runtime remain unperformed.


## S96.1 GitHub intake and controller checkpoint, 2026-11-18

The third read-only GitHub refresh completed6845b3/session92894/finalebc1a7exit0 at10:03:52UTC. All four snapshots remain byte-identical:11true open issues,6open PRs,237all-state PRs and no recent issue rows. All87existing acceptance mappings, explicit exclusions and S97parking remain. No new issue, PR, changed head or remote mutation was observed. Existing adopted contributions remain in S96.1.

F375 initial-loader3 independent source review5b65f49c records0defects0smells0nitpicks, source-closing Q266/Q267 only. Actual file-only admissionb2a2b7/session97923/final06b196exit0 produced receiptfdf1b52b,25233input rows and375391successful same-handle closes. Independent actual review700cd671 records0defects0smells0nitpicks. Root genuinely adopted this finite IO result at7dde10, declaration4cb3bdd6. Candidate execution remains false. All26sensitivity requirements, compatible genuine v2context proof, separate ten-control grant and actual ten controls remain pending. The wider276controls,174production projections, physical guard mutants, negative proof, P1 and build remain unperformed.

F349 concrete external-owner source reviewe7ace77c records0defects0smells0nitpicks. This qualifies source only. Initial cached caller and all nine component controls remain unqualified. The separate source-only caller proposal is in progress. Actual Source3/Target3, forty BASE/GREEN requests, twenty staged sensitivities and all product acceptance remain pending.

Native12 independent review86877490 records one continued Q262defect,0smells0nitpicks. Actual bootstrap_contain at native_monitor.py:746/:757/:759/:760 ignores its supplied owner and drops later representation/stderr errors before the live hold. This is the SECOND failed Q262repair. INT retains Q262 and has escalated the complete invariant, actual callers, bounded diagnostic and genuine fault-control contract to independent agent native12_contract_escalation in investigating/contract-review mode. No third patch cycle is authorized before that escalation completes. Current21bootstrap controls and affected observer27requirements/28variants remain unexecuted.

All110formal feature states remain unchanged. Final integrated verification, Word16.115, quiet final-source F286campaigns, the sole hosted push/dispatch, three-host SemVer union, F321last, sprint review and sprint close remain due. No main merge, tag, publication, baseline recording or remote write occurred. Periodic cleanup has retired4845957262obsolete regular-file bytes after dual custody and actual reader/process checks, with physical shared-block reclamation unmeasured. Active sources, targets, Root evidence, held trees and non-rdocx Docker remain retained.


## Q262 independent escalation disposition, 2026-11-18

Independent contract escalation e6c19e127e1f972a6d85e4a0ddaf266a474f1aed017d08de73add745516f47ee is complete. INT adopts all C1 through C9 and the H1 through H12 caller/frontier matrix. Select one concrete WORKER-ONLY strict description helper in the existing private monitor file, used by owner.document, WorkerHelperContext.facts and worker-result supplements. Preserve legacy error_fact default and the entire ParentMonitor/Q238 block. Capture actual description/facts/JSON/encoding/write errors before fallback, retain original first and every actual later occurrence, explicitly mark unavailable/partial/nonprogress/oversize publication, and keep live ownership independent of diagnostic success. Do not retry failed descriptions or infer closure from fixture cleanup.

Root assigns normal private successor authoring to agent f386_source2_actual_review, queued until its current F349 initial-caller source packet is frozen and that author phase ends. That agent becomes the sole Native successor writer at that boundary, with at most two executable writers total. No third Native patch starts before this recorded contract adoption. Preserve exact Native12/failed report and author only a fresh private successor with current pins, full beforeimages/transformations, truthful unissued authority and all old21controls plus concretely scoped H1-H12. Different independent source review and separate actual source/IO/grant/control/result adoption remain required. The escalation does not close Q262, approve source or authorize runtime.

Periodic cleanup actualefed9cexit0 retired only original F349runner1 after exact R and permanent HOME63 verification, actual process-path absence and two current reader handbacks. Retired206525925regularbytes, cumulative5052483187regularbytes. Current runner2 includes complete historical beforeimages, and original custody copies remain intact. Physical shared-block reclamation is unmeasured. All formal feature states and final-gate debts remain unchanged.


## Actual finite controller progress, 2026-11-18

After independent healthy IO adoption4cb3bdd6, Root genuinely issued a compatible finite v2context37e48684 and exact ten-unit grant5ee92a47 at1e8849. The grant explicitly retains all26unexecuted initial-loader sensitivities and authorizes only ten named-helper UNIT cases, with no historical wait, production, full276/174, P1, build or feature credit. Actual3713df/session5427/final5b060aexit0 completed all ten assertion rows. SUMMARY809992ae is103249bytes, stdout544one completed cached-return frame and stderr0. Independent actual assessment is in progress and Root result adoption remains unissued. This does not waive the missing adverse checks or qualify wider authority.

F349 initial cached caller source reviewf4304942 records0defects0smells0nitpicks. Root separately adopted the exact reviewed bytes for fresh no-site profile/file admission. Actual observerd44a27exit0 establishes51startup source paths, default SIGCHLD and Kqueue API profile, with private values retained privately. Genuine source adoption002afdab and file-only IO grant414f764f were issued3dd410. Actual file admissionacc1b8exit0 retained receipt656773d4,181695bytes,333common immutable input rows,2413successful same-handle closes and371physical handle entries. stdout760one complete frame, stderr0. Candidate execution is false and component output remains absent. Independent actual IO review, actual Root adoption, genuine output creation, separate nine-case grant and all process components remain pending. All24initial-caller sensitivities,20staged main-runner sensitivities,40BASE/GREEN requests and product gates remain unperformed.

Permanent custody64 was independently copied1b9ebd/session46829/final196bb2exit0,2266files83365824bytes, manifest0ec1cf656421b2c37e5a82487379a2acd3f3342ef3564ed9c91ba7cc631fc454. Its scope ends before the later ten-unit grants/results and F349actual profile/IO, which require the next incremental checkpoint. No formal status, source baseline, remote or final-gate change follows these finite observations.


Actual ten-unit runtime review5333f774 records0defects0smells0nitpicks. It independently joins all ten physical result artifacts, two positives and eight exact production-helper refusal frontiers, unchanged25233inputs, source packets, actual30paired input closes and outer3713df/session5427/final5b060aexit0. Root separately adopted ONLY those finite unit results at a48efb, declarationa015e1a0 and runtime manifest4c394ca0. The actual result scope remains UNTRUSTED named-helper dictionary/set semantics with no historical wait, production, full276/174, guard-mutant, negative-proof, P1, build, feature or final credit. All26initial-loader adverse requirements remain unwaived and unexecuted. F349 actual IO review is now in progress. Formal story states remain unchanged.


## F349 actual owned-controller component checkpoint, 2026-11-18

Independent actual file-admission reviewf1a6d1b records0defects0smells0nitpicks. Root separately adopted only that healthy IO at945c45, declaration01de70f8, with component results and Rust still false. Actual exclusive Root mkdir564ee2exit0 created the previously absent secure output. New creation declarationf628a72d binds actual parent/new identity/empty membership/tool evidence after adoption. Root then issued the separate exact nine-component grant5332c0d0 at a40a19. All24initial and20main-runner sensitivities remain unwaived. TERM permission is limited to freshly verified owned groups and the exact deadline/quota/observer-error reasons, with KILL and unknown signals denied.

Actual cached component campaignd4d863/session76185/final83a80dexit0 completed9matched records,7ordinary Python fixture children and2UNTRUSTED predicate UNITs. Summary6dd3f3cb is5905bytes, stdout1302two complete frames and stderr0. The actual transcript is retained. A different reviewer is auditing actual wait/stream/resource/TERM/error/publication/tool correspondence before Root result adoption, which remains unissued. These cases supply no main40, Rust, Source3/Target3, product, full initial-loader/adverse or final-gate acceptance. All formal feature states remain unchanged.


Actual nine-component runtime review80a838bb records0defects0smells0nitpicks. It independently verifies all7actual waits,5permitted fresh-owned-group TERMs,35producer resources in36close attempts,7case and1summary publication objects,134217814stored raw bytes, retained6expected error occurrences, both terminal frames and genuine outer exit0. Root separately adopted ONLY those seven ordinary outcomes and two UNTRUSTED predicate UNITs at91547c, declaration7186f2e6/runtime manifestafa4f795. Failed targets remain failed. The24initial sensitivities,20staged runner checks and additional enrollment/fstat/selector/identity/unknown-containment frontiers remain unwaived. No main40, Rust, Source3/Target3, product or final authority is granted. A separate independent readiness investigation now identifies the minimum honest early gates before representative application/build, preserving history-dependent later checks. Formal feature states remain unchanged.


## Exact sensitivity frontier admission, Q-S961-INT-268

The ongoing different-agent source audit of /private/tmp/s961-f375-named-loader-sensitivities-proposal1 identifies a new defect in carrier.py:126-130/:165-169/:313-339/:375-376. An unrelated real listdir error before the planned post-list fault can become the first inventory error, trigger the scheduled close faults and satisfy the current F20matched checks without the intended body frontier ever firing. F24also accepts an arbitrary failed inventory, and healthy-close companions do not reject extra source close/observer errors. Faithful serialization of an error is not proof it was the expected admissible control error. This is a static source counterexample, not an executed runtime failure.

INT registers this F375 control-frontier remediation in S96.1 and adopts exact per-case reached-stage, original first-object/saved-origin and complete allowed-occurrence classification before matched success and before any expected-hold interception. Add meaningful wrong-frontier and unexpected-later-error negative companions. No broad expected-error waiver, message-only match or setup/hash refusal earns a deeper control. Preserve frozen carrier1 and let its independent audit END before a distinct normal repair. No actual carrier grant or result has been issued. This finding changes neither the previously adopted healthy file IO nor the separate actual ten named-helper UNITs or F349nine outcomes. All26initial sensitivity requirements remain unqualified, with existing missingness retained.


## Exact native hold-control phase matching, Q-S961-INT-269

The different-agent full Native13 source audit identifies a new control-disposition defect at /private/tmp/s961-f387-characterization-controls-proposal13/native_monitor.py:1099-1100/:1133-1134/:1012/:1035-1037/:75-88. H06/H09record actual precondition R with representation in its phase name, while the hold classifier accepts only diagnostic for that phase. The later duplicate one-shot fire cannot add the accepted occurrence. A legitimate named control therefore reaches the foreign-later-fault assertion, after which the real hold disables the control operand and remains live. This is a static source counterexample, not an executed hung control or a new worker Q262failure.

INT registers this F387 control-phase remediation in S96.1 and adopts one exact shared precondition phase at its real acquisition and classifier, removes redundant one-shot acquisition, and requires discriminating correct-phase and wrong-phase/unexpected-later-error controls. Do not broaden the hold escape to arbitrary errors or phases, disable production containment, or claim an unexecuted control passed. Preserve frozen Native13 and let the independent full audit END before a distinct normal repair. The complete worker Q262assessment remains part of that separate audit. No Native13runtime/grant exists, and no prior bounded result is relabelled or expanded.


## Full source-review and preparation checkpoint, 2026-11-18

F375 carrier1 full independent source review3bed6415 completed1defect Q268,0smells0nitpicks. It covers every wrong-frontier, missing injection-origin join, healthy-close and pre-interception route in the adopted recommendation. A distinct normal carrier2 repair remains queued, never edits frozen carrier1 and cannot run before fresh source review/authority. The same actual-origin discriminator invariant was prospectively applied during new F349controller authoring before freeze: actual UnitFixture.raise_observed at loader.py:68/:75acquires under the SAME ActionErrors before witness allocation, and controls.py:71joins ordered actual injection/capture origins including both archive closes. Complete pre-correction bytes/directions remain documentary. This is Q268followthrough to another consumer, not an executed new failure or a completed current source qualification.

Native13 full independent review797a2110 completed1defect Q269,0smells0nitpicks. The actual Q262worker mechanisms are source-addressed within that full caller boundary, with all runtime qualification and global closure still pending. Native14 normal repair by f386 is separately authorized for the single shared phase, removal of duplicate acquisition and the same real history policy with correctly scoped positive/wrong-phase/extra-later matcher companions. Production unknown containment remains strict. All actual controls, SDK/OS/C2 and provider/final gates remain unqualified.

F349 controller-controls1 is frozen, manifest0771e893/326payloads414464798bytes/144directories, with guarded real entries and explicit shared-function UNIT operands. Its25component schedules and all20requirements retain explicit missing early/staged coverage, trusted entry and campaign persistence/containment. Different-agent full current source review is in progress, no source approval or execution. A separate F354representative SOURCE-only design prototype is being authored under sole planc31a6155and actual F342ancestry, with exact BASE/PROPOSED maps and unresolved rows retained. No current product edit, feature approval, Source3/Target3or Cargo authority follows.

The fourth read-only GitHub refresh98c6cb/session15831/final5c88c1exit0 at10:55:03UTC remains byte-identical across all four queries. Current scope remains11true open issues,6open PRs,237all-state PRs and all87mapped acceptance rows with exclusions/S97parking preserved. No new or changed GitHub record, head or remote mutation occurred. Formal110feature states remain unchanged, registrythroughQ269and nextQ270.


## GitHub refresh and representative validation checkpoint, 2026-11-18

The fifth read-only GitHub refresh5b1ce2/session86214/final9b2a64exit0 at12:10:10UTC found all four snapshots unchanged:11true open issues,6open PRs,237all-state PRs and no recent issue rows. All87acceptance mappings, existing exclusions and S97parking remain in effect. The initial network-restricted attempt failed to connect and supplied no current intake evidence. The successful network retry made no remote mutation. No new F-ID or Q-ID is required by this refresh.

F349 controller-controls source review67ae7744 records0defects0smells0nitpicks only in its declared partial source scope. All25schedules remain unexecuted, with initial-entry, persistence, containment and remaining early/staged coverage debt explicit. Native14 source review12871815 and separate initial-launcher source review9fdad3c2 record0defects0smells0nitpicks. This source-addresses the Q262worker mechanisms and Q269phase control only. Actual initial file admissioncbc330/session25269/final9a4fa1exit0 has a retained receipt/raw/close-tail/tool history and is undergoing independent actual audit. No bootstrap grant, control-result adoption or product acceptance follows from its exit0. All24launcher sensitivities remain missing.

The finite F354private design experiment has actual BASE scoped compile and regression build success, positive discovery of exactly two public witnesses, and two actual semantic RED failures at namespace counts3versus1and2versus1. The special/custom failure reaches footnotes only before stopping, and the retained-VML failure reaches the zero-initial-add save/reopen followed by next mutation. Unreached iterations remain unverified. The proposed source scoped compile752a73/session43771/finald7723fexit0 passed. Its regression binary build5d5851/session99643 is in progress, so no proposed GREEN or mutant result is recorded. Expanded proposal2tests and sensitivity carrier2 are frozen for different-agent source audits. No formal feature state changes, design approval or new worker claims occurred. All final sprint gates remain pending.


Actual F354proposed regression build5d5851/session99643/final0ced2eexit0 completed. Cargo JSON identifies the actual existing regression artifact,235908496bytes/SHA51ebf7e8. Positive discoveryb493cd/session41344/finalff5664exit0 lists exactly the two intended witnesses. Genuine Root body grant30b02dc0 preceded actualbbe568 immediateexit0, with2passed0failed0ignored and empty stderr. This is public representative RED/GREEN evidence, pending different-agent actual audit, and supplies no private Source matrix, rollback, mutant, full acceptance or design approval. The unchanged live Source1trees and separate targets remain retained.


## Native cached program syntax refusal, Q-S961-INT-270

The first actual Native14bootstrap invocation B01fresh-valid launchedc432cf/session56362/final4bb2e0exit2. The trusted initial caller reached compile of the exact admitted cached monitor and reported SyntaxError at /private/tmp/s961-f387-characterization-controls-proposal14/native_monitor.py:1204. The expression joins the __traceback__ attribute token directly to if. The authoritative source fragment HOLD-CONTROLS14.py.txt:272contains the same error. This is one syntax-validity finding, separate from Q262worker error custody and Q269phase matching. No monitor/control body ran, no BOOTSTRAP output exists, stdout is empty and the remaining33case invocations were not launched.

INT registers this remediation in S96.1 and adopts a fresh preserved successor with the minimal lexical fix in both actual assembled program and authoritative fragment, complete source/caller identity reconciliation, different-agent full review and new genuine admitted execution. Preserve the entire failed source, exact grant/handoff, actual1373byte stderr and real tool transcript. The failed frame retains two same-object error occurrences, counts129513opened/closed_without_error with0closeerrors and an empty literal roster, but exports no complete per-handle table for this failed phase. Do not borrow the earlier healthy IO ledger as this process's complete close proof, count compile failure as semantic control success, overwrite spent paths or claim the unexecuted schedules passed. All24initial sensitivities and wider native/product/final gates remain pending. The independent actual failure/source audit is in progress. Registry now throughQ270, nextQ271. Formal feature statuses are unchanged.


The independent Native14actual failure auditc2fcea08 is complete with1defect Q270,0smells0nitpicks. INT adopts its full disposition and the minimal fresh Native15source repair. The syntax refusal supplies no Q262/Q269control outcome. Native15source authorship is separate from that ended audit and no new actual syntax/control permission is issued. F354public actual review560cfd9a completed0defects0smells0nitpicks, and Root separately adopted exactly its two BASE RED/two PROPOSED GREEN witnesses at e32784, declaration55400822. Both actual binaries,471734912bytes total, are copied and verified into local custody before proposed cache retirement. The expanded F354Source2source review2d9a99e9 is clean only within its declared incomplete source scope. Fresh complete Source2assembly560024/session10409/final591586exit0 enrolled5338files142219070bytes, source catalog6d4a17d8, separate fresh Target2. Scoped compile57b7fb/session75498/final35fea2exit0 passed without warnings. Its Native/lower library build e7d747/session55701is in progress, with no new private body or mutant result.


## Retained Field positive-history admission, Q-S961-INT-271

Actual F354Source2 Native bodyef4448 immediateexit101 reports6passed2failed, lower body724697 immediateexit101 reports1passed1failed, and transport bodya98e05 immediateexit0 reports1passed. All11intended tests were positively discovered and separately authorized. At /private/tmp/s961-f354-proposed-source2/crates/rdocx/src/document.rs:108442the retained-Field positive fails inside serialized_note_fragment_in before the generated append. At /private/tmp/s961-f354-proposed-source2/crates/rdocx-oxml/src/document.rs:32954the lower positive fails later during selected-paragraph composition after successful note emission. Both actually return normalized-result preflight refusal. These fixtures assumed additional real Field publication history would fit a single physical-input allowance. They do not demonstrate a new product regression, successful retained-Field positive or mutant kill.

INT registers this F354test-contract remediation in S96.1 and adopts preservation of the exact failures, a genuine existing frozen/prepared Field producer history if it supplies the required allowance, and separate honest refusal controls. Actual text.rs:4152-4198accounts publication demand against selected original-range allowance. Actual template_model_field_origins at document.rs:6564-6588uses real prepared receipts bound to current_fields, which these fixtures leave empty. Never enlarge quotas, fabricate a receipt/counter, infer new original input from model equality or relax Source roles. If no current callable producer qualifies the positive, retain the exact positive as blocked and reconcile the contract rather than manufacture a pass. Independent full actual audit is in progress.

## Sticky refusal classification, Q-S961-INT-272

The other actual Native failure at /private/tmp/s961-f354-proposed-source2/crates/rdocx/src/document.rs:108486expects scoped-operation-resource-admission wording. The repeated helper does refuse, but actual compose_sources at lower document.rs:7348-7356passes the guard through field_work.writer_error and text.rs:4916-4920canonicalizes the sticky message to normalized-result preflight refusal. This is a distinct test expectation finding, not observed successful reuse of an exhausted operation.

INT registers this F354test-contract remediation in S96.1 and adopts asserting the actual stable normalized sticky refusal, unchanged held bytes and later-consumer rejection, with an independent fresh physical sibling. Preserve the first failed test and change no product quota, error mechanism or Source contract. A fresh reviewed source successor and real later results remain required. The Source2M6healthy bounded calibration passed, but no mutant was applied or killed. Native root/lexical/generic/None/final-special rollback and existing transport checks passed only their literal assertions. All other acceptance and final gates remain due. Registry now throughQ272, nextQ273. No formal feature state changes.


## Whole-program token separation across cached consumers, Q-S961-INT-270

Q270extends to the same lexical-separator invariant in the F375cached carrier, rather than allocating a duplicate finding. After independently audited healthy IOa2c26f86, Root actual0af9ad/session49429/finalcbb9d3exit0 requalified6750inputs and adopted finite IO627fc7c8, then issued separate35component grantb6955fc1. The first Root adoption utility refused its own incorrect output-versus-AUTH cwd check before writing any adoption/grant. That metadata mistake and its failed log are retained, with the corrected separate decision actual above.

Actual component requestfbf107/session60890/final9c4081exit2 reports SyntaxError at /private/tmp/s961-f375-named-loader-sensitivities-proposal2/carrier.py:464. The actual source joins the __code__ attribute and and keyword without a separator. Whole cached compile failed before carrier execution or main. Stdout is empty, stderr1353bytes contains the original and propagated same-error origins, output remains empty and all35control bodies remain unexecuted. Its failure frame reports80495opened/closed_without_error,0closeerrors and an empty literal roster, without a complete failed-phase per-handle table. Preserve this finite observation rather than borrowing the earlier80459-close healthy IO ledger.

INT retains Q270and adopts a fresh preserved carrier successor with minimal token separation, authoritative-source consistency, different-agent full review, and explicit exact whole-program syntax qualification before a new component execution. No quota, frontier policy, fixture ownership, failed-target or Q268mechanism relaxation is authorized. Do not modify carrier2, its spent caller/authority/failure evidence or reuse historical IOas new-source authority. This F375consumer had not been repaired for Q270, so its first observed compile refusal is not a failed Native15repair. Independent actual failure assessment is pending. Registry stays throughQ272, nextQ273.

Separately, Native15source reviewae3b3f66 and actual syntax-only reviewb7ba10c1 are clean0defects0smells0nitpicks in their stated scopes. Root actualf646a9 immediateexit0 compiled all4exact programs201608bytes without executing them, receipt e2ecf191. Root finite disposition654d1c/7e34a360adopts that grammar evidence only. All34bootstrap IDs/48outer+3inner and Q262/Q269runtime remain unqualified. Native15new initial caller2 is separately being sealed, with actual IOand syntax adoption required before any new control grant. F354Source3is frozen and under a different full source audit for Q271/Q272. Its proposed genuine preparation and sticky correction remain unexecuted. The new Source2public consumer test passed actualc54d1c/session85725/final25b15cexit0,1passed0failed, pending independent actual assessment. No formal feature status or final sprint gate changes.


## Shared-record prose punctuation, Q-S961-INT-273

Independent metadata scan037271 found one repeated prose semicolon at docs/hld/14-development-backlog.md:11357, docs/sprints/BACKLOG.md:2172, docs/sprints/CURRENT_SPRINT.md:2119 and docs/sprints/SPRINT_PLAN.md:5628. INT adopts the direct punctuation repair in the existing shared paragraph, replacing it with a full stop. This is one metadata finding across four consumers, with no product, acceptance or feature-status change. The actual public-consumer audit remains0defects0smells0nitpicks in its own test scope. Root will rerun the prose/diff gates before checkpointing. Registry now throughQ273, nextQ274.


## Corrected representative evidence checkpoint, 2026-11-18

F354 Source3 passed the scoped check and Native/lower library build. All 11 positively discovered private tests passed: eight Native, two lower and one selected-note transport witness. Independent actual review 67e8947a reports zero defects, smells and nitpicks. Root separately adopts exactly those results. Q271 and Q272 have corrected fixture, held-input, paid-copy and downstream observations. No mutation was applied or killed, and full R1-R4/A1-A9 acceptance, contract approval and final riders remain open. Independent review 9943517f and separate Root adoption also cover the one additional Source2 public consumer test for both families and mutation orders.

Carrier3 source review cb83ba6b is clean only in its source scope. Both Q270 token separators are corrected, but its two cached runnable programs still need actual syntax qualification and current-source caller admission before any of the 35 controls. Native15 caller2 source review ce5ec6bd is also clean only in its source scope. Its actual IO, genuine syntax adoption and new finite bootstrap authority remain pending. The original failed launches are preserved. No formal feature status changed, no final gate passed and no remote write occurred. Q273 punctuation repair passed the global prose check, adapter drift check and diff check. The next unused finding ID is Q274.


## Current carrier catalog identity, Q-S961-INT-274

The independent source audit of the proposed F375 caller2 found that /private/tmp/s961-f375-sensitivity-initial-loader-proposal2/SOURCE-INPUTS.json:23 still declares the old carrier2 hash e1e9b4b, while its current cached-program row and actual carrier3 are f99975a6. Runtime uses the correct explicit carrier constant and closed packet. No wrong-code execution is demonstrated, and this proposed caller has not run. This is one inconsistent current immutable catalog pin.

INT registers the finding in S96.1 and adopts correcting the scalar to the actual current carrier identity, reconciling all declared current pin representations and checking that consistency in the metadata construction. Preserve the frozen proposal and let its full independent audit end before a separate normal successor phase. No current AUTH2, IO adoption or component authority follows from the incomplete review. The 35 component cases remain unexecuted. The next unused finding ID is Q275.


Q273 also applies to the same punctuation defect in the earlier Native15 caller2 review at .claude/reviews/F-X387-bootstrap-root-launcher-source-pass-2.md:67. The global scanner had not covered that review while it was untracked. INT preserves the exact original returned report and makes only the punctuation repair, without changing its source findings or code scope. Explicit new-report checks and staged checks now supplement the tracked-file scan. Native15 AUTH2 retains its original trust and a separate punctuation-only metadata amendment and current trust reference. Source, observer and runtime profile evidence are unchanged. No old authority or review hash is silently overwritten.


## Restart68 evidence and F387 provider dependency

Permanent checkpoint68 was verified after restart. Temporary originals are absent, so all copied physical identities and spent grants remain historical. Fresh F354 source reconstruction is metadata-only pending new qualification. Independent historical M5 review f303e95f records zero defects, smells and nitpicks and proves only the first inline-footnote paid-copy discriminator after equal XML and actual reader/model consumers. Root adopts that finite result. Actual restoration, healthy-after execution and the remaining iterations are still due.

F387 independent full product contract pass2 f35c92c8 records zero defects, smells and nitpicks in the explicitly blocked draft. Q195's actual second-comparison lifecycle is source-addressed. Q194's exact bounded characterization remains required before approval. INT adopts the genuine F-X386 LOCAL provider edge and synchronizes the plan and HLD dependency headers. F386 remains approved with actual implementation completion and integrated ancestry still due before F387 claim. No formal feature status, approval or runtime acceptance changes.

Read-only GitHub refresh35f349/session27524/final2c2fe3 at18:37:17UTC found all four inventories unchanged,11true open issues and6PRs, with all87acceptance mappings retained. The first policy attempt was blocked by sandbox process/network access. Post-dependency actuald2c3a0/session11163/final0ad858 exited0 with256tests and2skipped. The earlier unrestricted run also passed. Prose and adapter checks passed. No remote write or final sprint gate occurred. The next finding ID remains Q275.


## Current nested evidence references, Q-S961-INT-275

Independent F375 admission review fb8bcf51 records one defect, zero smells and zero nitpicks. Frozen caller4 source-adoption template:4-9 pairs the current carrier4 review path with historical carrier3 row cb83ba6b. Root issuance utility IO4:28 copies it without current-row validation. Actual authorized15dc79 immediate2 fails the exact equality guard at ROOT-INITIAL-LITERAL.py:514 before closed-packet admission or candidate execution. The issued adoption retains the same stale row. This is distinct from Q274's carrier program scalar pin. Both failed attempts and prior source-zero review remain unchanged.

INT registers this F375 evidence-reference remediation in S96.1 and adopts deriving every non-null current nested path,row reference from actual current files and validating the complete recursive current-reference set before source freeze and Root issuance. Future actual references remain null until issued. Historical references remain separately labelled and never repinned as current. Preserve the equality guard, primitive, all29sensitivity requirements and existing budgets. Use a fresh caller successor with preserved caller4 and AUTH3 failures. No file-only IO adoption or component authority follows from failed admission. The failure reports749successful closes and an empty literal roster, without a complete failed-phase handle ledger. No broader FD proof or35case result is claimed. Registry now throughQ275, nextQ276.


## Restart70 finite verification checkpoint

F354 M5 historical negative and fresh restored transport positive are independently qualified by ec51266a and separately adopted. M6 actual extra-constructor negative, two passing companions, exact inverse and three newly built healthy positives are independently qualified by8453e7b2 and6ea1be86. Root finite adoption7dd3d02a covers that M6 cycle only. Full R1-R4/A1-A9 and design approval remain due.

F375 actual98ab93 compiled both exact whole cached programs without execution. Independent grammar review ffa48720 is clean and Root separately adopted that grammar-only result. Q275 repair, successful current IO and all35component schedules remain pending. Permanent checkpoint70 manifest51af6136 preserves13562files967456306bytes at its explicit boundary. Subsequent active proposals and review results are outside that snapshot. Verified M5 cache retirement removed9413regular files5332586756bytes, with evidence retained. Cumulative retired regular bytes23463053913, physical shared-block reclamation unmeasured.

Actual policy c56907/session45296/final260a34 exited0 with256tests and2skipped after registry changes. Prose, adapter drift and diff checks passed. All110formal feature states and final gates remain unchanged. No remote write, main merge, tag, baseline recording or publication occurred.


## Current actor documentation, Q-S961-INT-276

Independent F375 caller5 full source review0404b78f records zero defects, one smell and zero nitpicks. The current PROTOCOL.md:5 still calls failed historical AUTH3/run4 and existing syntaxAUTH1 absent. CALLER-RESOURCE-MATRIX.md:5 calls proposal4/AUTH3/run4 current, contradicting the actual proposal5/AUTH4/run5 header. Appended successor text leaves those preceding present-tense claims unqualified. Operative constants and the Q275 nested-reference source repair are correct, but the complete source packet is not clean.

INT registers this documentation remediation in S96.1 and adopts one consistent current actor contract, with historical text explicitly preserved under predecessor scope. Existing syntaxAUTH1 describes finite actual grammar evidence awaiting proper adoption, never absence or component permission. Preserve caller5, its actual source report and all prior failures. Use a distinct normal successor with complete namespace/reference consistency and unchanged primitive,29sensitivity requirements, carrier4/literal3, quotas and gates. No AUTH4, run5, trust, IO or component operation was created from this nonclean packet. Registry now throughQ276, nextQ277.


## Exact application output mode, Q-S961-INT-277

Independent F387 application-mode source audit7effceea records one defect, zero smells and zero nitpicks. Preserved Source6 apply_same_tree.py:251 requests0644for staged comparison bytes but its writer never establishes that mode independently of umask. Under the proposed fresh Root077profile, the file would be0600. Staged bytes can pass, replacement:367retains0600, and post-check:371rejects at the exact source-mode guard:230 after the receipt publication. This is a conditional source counterexample, not an observed application failure or proof that lost Source2 lineage was reached.

INT registers this F387 helper remediation in S96.1 and adopts same-handle fchmod of the explicit requested mode inside the existing guarded writer body before successful fsync/completion. Preserve first error and saved traceback, actual same-handle close and fatal later or unknown-close policy. Mode-setting failure remains body failure. Preserve each caller's explicit0644,0600or0700intent. Do not weaken umask, source catalog, exact mode checks, quotas or source roles. Preserve the whole historical helper and review, then apply the repair as an explicit normal Source7 proposal change. Actual Base/source/application/profile/controls remain unqualified. Registry now throughQ277, nextQ278.


Q277 also covers the archive-output publisher. Independent source audit34fc28b3 records one additional concrete consumer, zero smells and zero nitpicks, without a duplicate finding ID. Preserved apply_same_tree.py:284requests the source executable mode, while:306requires exact correspondence. Proposed077would reduce a real0755artifact archive to0700and refuse before the controller's list/run stages. INT adopts same-handle fchmod of that explicit source mode immediately after output open inside the existing guarded copy body. Preserve both descriptor lifetimes, first error/traceback, fsync, actual cleanup and exact guards. Complete selected publisher inventory keeps controller records0600and fixtures0600or0700private. The old0700archive fixture does not expose the0755case. No actual archive failure or runtime qualification is claimed. Source7 normal remediation must cover both Q277publishers before independent source closure.


## Shared component output namespace, Q-S961-INT-278

Independent F375 actual failure review81f947cd records one defect, zero smells and zero nitpicks. Caller6 ROOT-INITIAL-LITERAL.py:11and issued component grant:184supply run6, while the selected immutable carrier4.py:737requires run4. Actualbb6965/session81481entered cached carrier main and failed at that exact predicate before output lstat, Plan initialization or any case. It remains in conservative containment at this review boundary, with no terminal or35case result. Its328501reported closes are not a complete failed-phase ledger or global resource proof.

INT registers this F375 composition remediation in S96.1 and adopts treating the selected carrier's output namespace as the shared contract. A fresh caller7 will align constants, static declarations, templates, docs and Root issuance to immutable carrier4 run4, with construction and freeze consistency checks across both consumers. Preserve the guard, cached program bytes, primitive,29sensitivity requirements, quotas and all gates. Root must first preserve and prove the historical empty run4 actor has no active dependency, explicitly retire it and create a fresh secure identity. No old output identity, failed grant or live grant mutation may substitute.

The independent full reached-path audit proves this invocation acquired no component Plan, case fixture, literal3 case execution, child or provider before:737. INT adopts a separate exact-process TERM only after failed evidence custody and fresh same PID/start/UID/argv revalidation, with no group signal or unknown production-owner release. Preserve the real signal and tool terminal as stopped failure, never a pass or successful finalizer. The report itself authorizes no signal. Registry now throughQ278, nextQ279reserved for the separate Source7 directory-schema finding under review. All broader qualifications remain pending.


## Physical directory delta fields, Q-S961-INT-279

Independent Source7 protocol reviewc0f269e3 records one defect, one smell and zero nitpicks. The defect is at apply_same_tree.py:374-377, which records directory st_size as bytes, while the two-directory delta allowlist:509permits size. A legitimate root size change from exclusive receipt publication:582would be rejected at:584after source and receipt changed, before the external after catalog. This is a conditional source counterexample, not an actual application failure.

INT registers this F387 directory-schema remediation in S96.1 and adopts the declared bytes/mtime_ns/ctime_ns delta only for the two existing named directories, with exact identity, owner, mode, link-count, membership and unrelated-directory checks retained. Reconcile producer schema and permitted fields directly, without a broad metadata waiver. Add meaningful actual root-entry size-change qualification and negative undeclared-directory companions through the existing private control entry. Preserve Source7 and all unperformed Base/application/runtime gates.

## Required control output contract, Q-S961-INT-280

The same independent review's separate smell is at ROOT-INPUT45-GRANT.template.json:50-60, which omits mandatory control_root consumed by input_binding_controls.py:463. The current consumer:464requires a private tmp child starting with s961-f387-source6-input-controls-. Filling only declared actual template fields can reach KeyError before cases. No current grant or runtime failure is claimed.

INT registers this F387 grant-contract remediation in S96.1 and adopts a null unissued control_root plus the exact accepted namespace in the current contract, synchronized with future Root issuance. Retain the existing consumer prefix as its stable selected-program contract, choose a genuinely fresh later actor and do not derive the output prefix from proposal or caller revision numbers. All actual root identities and authority remain unissued. Preserve the literal45schedule and its unreached/missing coverage. Registry now throughQ280, nextQ281.


## Mutation epoch decision label, Q-S961-INT-281

Independent M7b actual review261f5043 records zero defects, one smell and zero nitpicks. ROOT-FRESH-M7B-SOURCE-ADOPTION1.json:3and its producer ADOPT-AND-CHECK-M7B.py:37retain a copied M7a decision label. The actual M7b receipt, catalog, Native bytes and downstream check/build/body grants are correct and unambiguous, so this is not old-artifact reuse or a failed body frontier. The regression settings negative reaches:425163after actual note creation and distinct IDs. Three companions pass on their correct separate binaries. Metadata closure remains nonclean.

INT registers this F354 metadata remediation in S96.1 and adopts a separate explicit correction binding the exact original adoption, actual M7b receipt/catalog/Native identity and bounded scope. Preserve original producer, issued records, grants and raw results. Do not silently rewrite them or rerun unchanged bodies to fix a label. Independent numbered review must reach zero findings before current clean adoption or inverse authority. No M7b inverse or healthy-after result is claimed. Registry now throughQ281, nextQ282.


## Reviewed output contract and mutation checkpoint

F354 M7a exact inverse and four fresh healthy bodies are independently clean in1d603c31, separately adopted at77286a15. All eight healthy generic branches complete. M7b actual regression settings negative8d66bareaches the intended425163assertion after note creation and distinct IDs, while three companions pass on their correct separate Native/regression binaries. Independent pass2 37ef1ebc closes Q281 through the explicit preserved correction9d43769e. Root finite adoption3ceeba65 covers only those observations. M7b inverse and fresh healthy-after remain pending.

F375 cleanup review6d968967 independently qualifies the exact pre-fixture controller stop and historical empty-run4 retirement, with no component success, global closure or regular-byte cleanup claim. Actual controller terminal291f3dis143. Caller7 source review1d38048e is clean with selected carrier4 run4 shared across all current declarations. Root freshly created a different output identity, issued new file-only authority and launched current admission70e179/session75184. That admission is pending actual assessment at this checkpoint. All35cases/26original requirements/29own sensitivities remain unqualified.

F387 Source7 reviewc0f269e3 found Q279 and Q280, both adopted into a separate normal Source8 repair. Actual Base/application/control/runtime authority remains absent. All110formal feature states, final verification/Word/quiet campaigns/hostedCI/SemVer/version/review/close gates remain unchanged. Policyc2b665/session24704/finald37e72passed256tests2skipped after Q278-Q280, before Q281label metadata. Prose and adapter checks pass. Permanent71manifest740992f9 and72manifest7bb0d137 retain their explicit custody boundaries, with separate supplement9111b31b. No remote write, main merge, tag, publication or baseline recording occurred.


### F-X394, Bound saved-body edit work across qualified unchanged blocks

**Sprint**: S96.1
**Size**: XL
**Depends on**: F-X295, F-X298
**Test gate**: regression
**Spec reference**: 03-architecture.md operation-local ownership and context-qualified cache reuse, 04-opc-and-packaging.md bounded Source and transactional publication, 10-bindings-spec.md checked Word edit consumers and held handles, 12-testing-strategy.md discriminating work and installed performance qualification.

Issue455 and Q-S961-INT-282 own the saved complex-body performance gap beyond existing finite F-X297/F-X298 envelopes. Use the complete intake acceptance table below as the design work list. Registration selects design of safe block-local work reuse with explicit context dependencies, not an implementation or blanket identity shortcut. Bound and review the five phases before claims, splitting into explicit child stories if the actual contract requires it. Never silently reopen completed providers. Preserve all original F-X285/F-X286, Issue437/445, Source, resource, error, output and ownership contracts.


## Saved-body performance intake, Q-S961-INT-282

The user folds new GitHub work into S96.1. Read-only refresh8b71da/session50897/final9dff06 at2026-11-18T21:52:14UTC found new [Issue455](https://github.com/tensorbee/rdocx/issues/455), by hadim, with body SHA25647d8271fac77e1bf744d2404fac14e2eddcac379a601cf17ec9cf0661b2b2768 and comment6992008027. The inventory now has12true open issues,6open PRs and237all-state PRs. All six open PR heads are unchanged. The complete body, comment, inventory and comparison are preserved in .claude/scratch/S96.1-github-intake-20261118-2, manifest6b60717667babc6ac6e702a112bab49f401120fbdd4ea0e7cc2b16f534f200c4. No remote write occurred.

INT registers F-X394 as one provisional XL saved-body mechanism owner, pending design and unclaimed. Adopt the recommendation to close complex saved-block work outside existing finite envelopes, consuming F-X295 and F-X298 as formal providers. Actual provider completion and integrated ancestry are required before implementation. Consume F-X297's existing finite publication and F-X298's existing shared-block representation without reopening completed provider scope. Any newly needed instrumentation belongs to this successor. F-X367 bounds eligibility traversal, F-X303 coordinates package-open costs, F-X285 retains original numerical qualification and F-X286 retains complete authority/memory/history constraints. F-X393 is not a dependency unless actual template replay changes are selected and designed.

Design five bounded phases: measurement and actual-site counters, saved/nonplain text publication, consumption of existing shared blocks, context-qualified binding-inventory reuse, and staged-transaction reuse. The contributor's five-way proposal is not approval for blanket pointer-identity reuse, a mechanical representation change or five duplicate implementations. Inventory each fact and its dependencies. Recompute context-dependent namespace/frame, physical occurrence, prefix/offset, identifier/bookmark and Field/tab facts, or prove the exact dependency key and invalidation. Unchanged immutable block identity alone does not authorize a dependent projection, writer or earlier admission.

| Issue455 acceptance | S96.1 owner and evidence obligation |
| --- | --- |
| Supplied saved-body script | F-X394 preserves exact100/400sizes, three-target median, six reported failing calls, two positive controls and large<=1.5*small+1ms. Reporter results are not current RED or GREEN. |
| One mechanism across saved blocks | F-X394 requires actual work-site staged-save comparison, full-inventory publication, parse/serialize/clone and mandatory-visit observations. Actual extra-work sensitivities must fail after semantic success. Source predicates or instrumentation alone are not a repair. |
| Complex markup and context | F-X394 covers w:rsid attributes, w14:paraId, bookmarks, tab stops and Fields in neighbours and selected targets, opaque bytes, namespace changes, equal-new allocations, aliased physical occurrences, preceding insert/remove/reorder, no-op/refusal, held/fresh handles, save/reopen and next mutation. Preserve Source/Field/private identities, first errors and atomic publication. |
| Public-file calls | F-X394 retains all ten edit calls in the reported table, including Paragraph.replace_xml, structural table edits and notes, plus separate open/save observations. Authenticate both public inputs by supplied SHA256 and licensing. The qualitative few-milliseconds request needs a concrete reviewed target before design approval, with actual local-route comparisons and no hidden reduction. |
| Measurement and release composition | F-X285 retains original strict numerical contracts. F-X286 retains final memory/authority qualification. Ordinary installed release measurements and debug full-path equivalence are separate. Debug timing or structural work cannot qualify release latency/RSS. |
| Related records | Issues437/445 keep every separate original criterion and remain open until their own acceptance. PR449/451 remain unchanged as the comment requests. All87prior intake mappings, original exclusions and Issue381's S97 ownership remain. |

Both public files and the report's version/platform/callgrind claims remain unverified external inputs. The two supplied document SHA256 values are98f2c9b64a5c02ad6502f11e94d2990241c9c9ab31c6b67a476967c9dabf9336 ande6e71ef68d8f5aa53962273f3eb03324b51d563f37f00f544117254fffcbfb36. No contributor script or artifact has been executed. Normal sole design, independent contract closure, approved bounded scope, actual Base/fixed discrimination, mutants, microscope to zero and scoped/final gates remain required. The new scope creates no implementation, acceptance, timing, memory, provider completion or final-gate credit.

## Intake summary arithmetic, Q-S961-INT-283

Root found the existing BACKLOG summary omitted one registered row from its totals: actual749unique feature rows and418cross-cutting rows versus reported748and417, with actual92pending-equivalent rows versus91. INT adopts mechanically derived summary regeneration as F-X394 intake metadata work. After the new pending F-X394 row, actual totals are750features,419cross-cutting,622done,31in-progress and93pending-equivalent, with4archived omitted from status sums by the existing convention. No feature status or source changes. Approved backlog rows remain pending-equivalent for this summary. Existing LOCAL/final debt is unchanged.


## Issue455 intake validation checkpoint

F-X394 is registered pending with complete Issue455 body/comment and acceptance mapping. Actual policy79f77d/session97041/final12c828passed256tests with2skipped after registration and state resume. Intake correspondence96355d, prose,26adapter sync and diff checks passed. Actual F375finite35 reviewbaac0a62 reports zero defects, smells and nitpicks. Root read the full report and adopted only this bounded runtime in3ba9c98e. All26original/29caller and every wider product/final gate remain pending. F387Source8 independent source-onlydadff582 is clean, with grammar/application/runtime still absent. No existing formal feature status, remote record, baseline or source changed.


## Bounded restoration and Issue455 draft checkpoint

F-X394 sole draftb9a9f3e5 preserves every Issue455 row and five bounded phases. The exact private delta, context dependencies, work caps and public latency qualification still block approval. Actual pending-to-draft transitionade4ccpassed policy552376/session35263/finalfe1dc5 with256tests2skipped. Both public input SHA256 values now match actual downloads, with official source/licence pages retained and exceptions preserved. No rdocx input execution, API-count inference or timing acceptance follows XML-only inspection.

F387Source8 actual three-program syntaxcd00bf/session46170/final28150a passed, independent195367e5 reports zero defects/smells/nitpicks, and Root adopts grammar only in31c4bbb1. No module, control, Base/application, Cargo or product acceptance follows. F354M7b exact inverse and fresh check/combined build plus four healthy bodies passed, independent25378cac reports zero defects/smells/nitpicks, and Root adopts that finite cycle in761547cf. Prior negative scope remains first Footnote/false only. Other mutations and fullR/A remain pending. Permanent74manifestd785ec29 preserves440files2205197358B, with one symlink documented without copying or following it. No original deleted, new cleanup, remote write, baseline recording or final acceptance occurred. Next finding ID is Q284.
