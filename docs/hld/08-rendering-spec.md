# 08, Rendering spec


Timeline axis scaling keeps materialized Custom paths and their text rectangle consistent with center-resized bounds before group-clip projection. Move/line points, every cubic control/end and text-rectangle coordinates use the actual signed factors. Rectangle and fallback geometry remain dynamically sized. Overflow declines the whole candidate with the original shape and default resolved state. This bounded geometry repair preserves legacy font sizes, insets, stroke/shadow parameters and precomputed paint coordinates. It does not claim general emphasis fidelity for those separate domains.

Timeline soft-mask qualification covers direct leaf owners. Group-target timing retains the existing flattened hard-clip fallback with an explicit diagnostic. The neutral mask still composes an existing complete group scene once, including nested and overlapping children.

For an admitted PowerPoint opaque rectangle with a Gaussian outer shadow, the active soft wipe uses the bounding union of the foreground and the translated shadow support. The shadow support expands by one authored blur radius on each side. The existing directional progress ramp uses that union's axis and masks the complete group once. This branch qualifies direct axis-aligned wipe owners. Caller clip coverage applies once to the qualifying composed paint. The evaluator recognizes its full entrance clip by equality with its authored rectangle and can retire it after revealing the complete Gaussian paint, including after rotation. A caller override keeps its clip authority.

A uniform positive animation scale and rotation moves the admitted originally axis-aligned fixed-offset rectangle around the center of its original foreground and shadow bounds when a soft wipe is inactive. This shifts the foreground by the difference between the original and transformed offsets of that center. The animation also transforms the shadow offset and scales the radius. Independent motion keeps its original time and position semantics.

A completed PowerPoint sequential entrance wipe with fill hold keeps its alpha and visibility through a later numeric opacity animation or outgoing fade on the same target inside the active timing scope. Explicit visibility writes and geometric animations keep their own semantics. Remove and freeze keep their existing timing behavior.

## Bounded linear group opacity masks

LinearOpacityMask carries finite positive child-local bounds, finite distinct endpoints and at least two ordered 0 through 1 stops with finite 0 through 1 alpha. RGB is ignored, interpolation is linear in alpha with pad extension, and paint outside bounds is transparent. Invalid masks make the raster/SVG group contribution transparent. Multiple masks multiply over the whole composited scene, including original effects and overlapping descendants, before one group opacity application. Raster and SVG share this contract without copying the scene or its text.

The ordinary PDF writer ignores `LinearOpacityMask` while emitting child text once and retaining ordinary clips, transforms and opacity. Checked conformance refuses the unsupported effect. Authored partial soft wipes disclose this limitation in the existing frame diagnostic vector. No soft-wipe PDF fidelity is promised.

SmartArt profiles use their independent native text owners. Cycle text frames are 135.703070866 pt squares with 4.6 pt body insets. Pyramid text frames use 192, 249.6 and 374.4 pt widths with 4.4 pt insets, independently of their painted trapezoids. List preserves its roundRect preset text rectangle and uses 15.24/0/15.24/0 body insets. Hierarchy and relationship use 12 pt insets and matrix 8.7 pt. Native defaults use90 percent line spacing, zero before and35 percent after, with first/last paragraph spacing suppressed unless explicitly assigned. Explicit data paragraph values remain authoritative. Native qualification and shadow paint-domain fidelity stay separate.

Owners: `oxml-layout` for the types, `oxml-pdf` for the shared PDF and raster
backends, `rdocx` for native Word SVG, and `rpptx-render` for the slide
pipeline.

## The seam that makes this cheap

The `crates/oxml-pdf` backend consumes `oxml-layout::LayoutResult` and
uses `oxml-media` for image format and header metadata. Its writer, font,
image, and raster modules support the existing text, line, rectangle, image,
link, metadata, and outline paths. `rdocx` uses this backend directly, and
`rdocx-pdf` contains only the deprecated `pub use oxml_pdf::*` compatibility
shim. The shared contract is:

```rust
pub struct LayoutResult { pages: Vec<Arc<PageFrame>>, fonts: Vec<FontData>,
                          metadata: Option<DocumentMetadata>, outlines: Vec<OutlineEntry>,
                          diagnostics: Vec<Diagnostic>,
                          structure: Option<DocumentStructure> }
pub struct FontData { id: FontId, family: String, data: Arc<[u8]>,
                      face_index: u32, bold: bool, italic: bool,
                      variations: Vec<([u8; 4], f32)>,
                      synthetic_bold: bool, synthetic_italic: bool }
pub struct PageFrame { page_number: usize, width: f64, height: f64,
                       elements: Vec<PositionedElement>, background: Option<Paint> }
pub struct SourceNodeId(NonZeroU32)
pub struct SourceSpan { node: SourceNodeId, char_start: u32, char_end: u32 }
pub struct DocumentStructure { root: StructureId, nodes: Vec<StructureNode> }
pub struct StructureNode { id: StructureId, role: StructureRole,
                           children: Vec<StructureId>, alternate_text: Option<String> }
```

`TextSegment` and `GlyphRun` each carry `source: Option<SourceSpan>`. The node
is meaningful only within the result that allocated it. `char_start` and
`char_end` are exclusive Unicode-scalar offsets, not byte, UTF-16, grapheme, or
glyph-cluster positions. Word assigns spans before shaping. Its initial text
projection assigns one shaped segment to each formatting and provenance span.
The shared line breaker alone discovers UAX 14 opportunities (including across
adjacent legacy text run boundaries so mid-word run splits do not introduce
artificial break opportunities, while in Word mode also allowing Word's break
after ASCII U+0020 spaces before UAX 14 LB13 punctuation outside opening-bracket
`OP SP*` contexts while leaving UAX 14 LB15 and LB17 intact), reshapes each exact byte slice, and
subdivides the scalar source range, so every wrapped fragment retains an exact
contiguous source range. When a plain or legacy-shaped uninterrupted Word text
group (without opaque origins, fields, or notes) still exceeds `line.limit` on
an empty, non-float-narrowed line (`line_prefix_width == 0` and
`line_suffix_width == 0`), Word mode wraps it at the farthest fitting grapheme
cluster boundary (taking at least one cluster per line and keeping trailing
hanging spaces attached) while preserving formatting, hyphenation break points,
and source spans. Float-narrowed lines stay unsplit so pagination can clear
below floating obstacles. U+0020 spaces that end a
line hang past it, as on the rich path and in Word and PowerPoint. The fit test
leaves them out, the breaker splits their glyphs off the last fragment without
reshaping it, and alignment and justification leave them out. Word paints no
underline, strikethrough or highlight on them. A no-break space stays part of
its word. A language-aware inline
item additionally exposes embedded Liang opportunities for the `en`, `fr`,
`de`, and `es` BCP 47 primary subtags. On overflow it tries candidates from
right to left and selects the farthest opportunity whose prefix plus a shaped
hyphen fits. Unsupported languages, omitted document enablement, paragraph
suppression, and ordinary text retain UAX 14 behavior. The chosen prefix and
suffix keep exact source spans. The separately shaped conditional hyphen has
the preceding run's formatting and `source: None`, as all generated text does.

An empty Word paragraph contributes one `TextSegment` with empty text, zero
width, no glyph ids, and the resolved paragraph-mark font metrics. Its source
is the paragraph node at scalar range `0..0` when provenance is requested and
`None` otherwise. The original empty-line box remains unchanged, so the
carrier does not move later content. PDF font collection and emission skip
empty no-glyph runs, and raster draws no pixels for them.

The shared raster surface accepts an exact caller-selected page list and a
concrete output format:

```rust
pub enum RasterFormat {
    Png { transparent_background: bool },
    Jpeg { quality: u8 },
    Tiff,
}
pub struct RasterOptions { pub dpi: f64, pub format: RasterFormat }
pub enum RasterOutput { SeparatePages(Vec<Vec<u8>>), MultiPageTiff(Vec<u8>) }
pub struct RgbPage { pub width: u32, pub height: u32, pub rgb: Vec<u8> }
pub fn render_pages(layout: &LayoutResult,
                    page_indices: &[usize],
                    options: RasterOptions) -> Result<RasterOutput, RasterError>;
pub fn render_page_to_rgb(layout: &LayoutResult,
                          page_index: usize,
                          dpi: f64) -> Option<RgbPage>;
```

The backend validates finite positive DPI, non-empty selections, duplicate
indices, bounds and JPEG quality before encoding. Caller order is preserved.
PNG can keep unpainted pixels transparent, although an authored page background
still paints normally. The default opaque PNG wrappers remain byte-identical to
the historical entry points. `render_page_to_rgb` takes a zero-based page
index and a DPI. The shared raster pipeline rounds each page dimension in
points up after scaling by `dpi / 72`. It composites over white and returns
packed RGB888 bytes without PNG encoding. Pixels run left to right in each
row, rows run from top to bottom, and there is no padding. The stride is
`width * 3` bytes and the buffer length is `width * height * 3` bytes.
The function returns `None` for out-of-range page indexes, non-finite or
non-positive DPI or page dimensions, or more than `64 * 1024 * 1024` pixels.
JPEG composites alpha over white. TIFF is one opaque, deterministic and
lossless multi-page stream.

**A slide is a page with a fixed size.** Font subsetting, ToUnicode CMaps, JPEG
passthrough, PNG inflate, soft masks, PDF assembly and the tiny-skia rasteriser
all carry over unchanged. That is roughly 1,667 lines the presentation side does
not have to write.

The `rpptx` facade expands the six exact pinned authentic SmartArt layout
programs into transient ordinary PresentationML groups before the shared
resolver runs. Authoritative data-node text, layout-owned decorative shapes,
quick styles, colours, connector paths, and the graphic-frame transform flow
through the same text, paint, effect, geometry, group, and clipping machinery
as ordinary shapes. A node's text colour comes from the colour definition's
`dgm:txFillClrLst` entry. When the list is empty, the quick style's
`a:fontRef` colour applies if present. Otherwise inherited text colour remains.
The centred layouts set node alignment and line spacing as
typed defaults that fill only what a data paragraph's own `a:pPr` leaves
unset, so a node whose data says `algn="r"` renders right-aligned rather than
as a labelled placeholder. An empty data paragraph takes no defaults. Static,
timeline, media, and animation entry points reuse that resolved group.
Unsupported or invalid programs retain a visible bounds
fallback and a stable diagnostic. The renderer never reads diagram XML or
treats a cached diagram drawing as authoritative.

The native notes and handout entry points compose ordinary presentation page
frames and then call the existing deterministic PDF and raster backends. Notes
pages use `notesSz`, master-first z-order, vector source-slide thumbnails, and
typed header, footer, date, slide-number, and speaker-note content. Handouts use
the six fixed one, two, three, four, six, and nine-up grids. Thumbnails preserve
aspect ratio, clip to their assigned cells, carry a one-point border and slide
label, and the three-up layout adds five note rules per slide.

Notes-slide placeholder overlays that have no complete-key match on the notes
master are skipped rather than aborting the page. The renderer reports each
skipped key in source order. It still fails closed for ambiguous or duplicate
matching, invalid relationship ownership, and a missing required slide-image
placeholder. With an actual notes owner, absent master placeholders are
omitted. Matched local absent or empty text bodies stay empty, and actual
local slide-number fields resolve on the render clone without changing the
saved owner. Ordinary local text is preserved. Notes without a notes owner
and handouts keep their separate master composition behavior.

Raster notes and handout output accepts finite positive DPI up to 600 and
rejects a decoded output estimate above 256 MiB before allocation. Deterministic
font mode, shared paint and geometry resolution, PDF assembly, and PNG encoding
are unchanged.

`Group` recursively emits a saved graphics state, its local matrix, optional
clip and opacity, its children, and a matching restore. `Path` emits geometry,
solid fill and solid stroke operators. The font, image, and link collection
passes use `walk` and depth-first leaf ordinals so nested content shares stable
resource identity with recursive emission.

## Extending `PositionedElement`

The obvious approach is to bolt `rotation` onto `Image`, `gradient` onto
`FilledRect`, `arrowhead` onto `Line` and so on. That is about ten new fields
across five arms, breaks every construction site in `rdocx-layout`, and **still
does not nest**, because `a:grpSp` transforms compose arbitrarily deep.

**Add exactly two arms instead.** Rotation, flips, group transforms, clipping,
all 187 presets and `custGeom` collapse into them, and rdocx's five existing
arms are untouched, so rdocx's output stays bit-identical.

```rust
/// 2x3 affine, row-major: x' = a·x + c·y + e ; y' = b·x + d·y + f.
/// Maps 1:1 onto the PDF `cm` operator and onto tiny_skia::Transform.
pub struct Transform { pub a: f64, pub b: f64, pub c: f64,
                       pub d: f64, pub e: f64, pub f: f64 }

pub enum PathCommand { MoveTo(Point), LineTo(Point),
                       CurveTo { c1: Point, c2: Point, to: Point }, Close }
pub enum FillRule { NonZero, EvenOdd }
pub struct Path { pub commands: Vec<PathCommand>, pub fill_rule: FillRule }

pub struct GradientStop { pub offset: f64, pub color: Color }

/// Content-addressed media handle. Replaces `embed_id`, which assumed one
/// global relationship namespace and is therefore invalid for pptx.
pub struct MediaId(pub u64);

pub enum Paint {
    Solid(Color),
    Linear { start: Point, end: Point, stops: Vec<GradientStop>, extend: (bool, bool) },
    Radial { center: Point, radius: f64, focal: Point,
             stops: Vec<GradientStop>, extend: (bool, bool) },
    Tile { image: MediaId, tile: Rect, transform: Transform },
}

pub struct Stroke { pub paint: Paint, pub width: f64,
                    pub cap: LineCap, pub join: LineJoin,
                    pub dash: Option<Vec<f64>> }

pub struct PathElement { pub path: Path, pub fill: Option<Paint>,
                         pub stroke: Option<Stroke> }

#[non_exhaustive]
pub enum Effect { OuterShadow { dx: f64, dy: f64, blur: f64, color: Color } }

pub struct Diagnostic { pub message: String }

pub struct GroupElement { pub transform: Transform, pub clip: Option<Path>,
                          pub opacity: f64, pub effects: Vec<Effect>,
                          pub children: Vec<PositionedElement> }

#[non_exhaustive]
pub enum PositionedElement {
    Text(GlyphRun), Line { .. }, FilledRect { .. }, Image { .. }, LinkAnnotation { .. },
    Path(PathElement),      // new
    Group(GroupElement),    // new
    MarkedContent { structure: Option<StructureId>, children: Vec<PositionedElement> },
}
```

`PositionedElement` and `Effect` are the two non-exhaustive enums. `PageFrame`
gains `background: Option<Paint>`, and `LayoutResult` gains
`diagnostics: Vec<Diagnostic>`. The two structs are also non-exhaustive and use
constructors that take their previous required fields, defaulting the new
fields to `None` and an empty vector. This surface is published in
`oxml-layout` 0.1.2.

### Why `Group` is the whole design

A shape's `a:xfrm` rotation applies to its fill, its outline **and its text**
together, so a group is the semantically correct carrier. A nested `a:grpSp`
with `a:chOff` and `a:chExt` becomes a nested `Group` whose transform is:

```
translate(-chOffX, -chOffY)
  · scale(extX/chExtX, extY/chExtY)
  · translate(offX, offY)
  · rotate_about(rot / 60000, cx, cy)
  · scale(flipH ? -1 : 1, flipV ? -1 : 1) about the centre
```

`rpptx-layout` freezes this mapping before the renderer boundary. For the
non-shearing path, the resolver factors accumulated group mappings into
child-coordinate scale and a remaining rigid transform. It materializes the
scale into every leaf's point bounds before resolving concrete geometry and
text boxes. Absolute line widths, font sizes, and effect metrics remain
unchanged. Every `ResolvedShape` carries only the remaining backend-neutral
rigid `group_transform`, which the renderer applies around the complete leaf.
Nested composition applies the child mapping before the parent mapping. Group
bounds do not create an implicit clip, and depth-first document order is
preserved. Missing group mapping components leave that group's contribution as
identity. A zero child extent uses finite unit scale on that axis and records a
stable diagnostic. A sheared or singular accumulated mapping records a
separate diagnostic and retains the previous affine fallback without claiming
general shear support.

Rotated text, rotated pictures, rotated gradients and clipped picture frames all
follow for free. Arrowheads lower into extra closed, filled `Path` elements
using the line paint, so they need no backend support. The renderer selects the
first and last non-degenerate path tangents and reverses the first tangent for a
head endpoint. Small, medium and large endpoint width or length use 2, 3 and 5
times the stroke width. Triangle has a tip and straight base, stealth adds a
half-length inset notch, diamond places its widest points at half length, oval
uses four cubic segments, and arrow is a closed chevron with one-stroke-wide
arms. Degenerate geometry emits no endpoint.

## The recursion hazard

**Three passes in the PDF backend must visit every leaf nested inside a
`Group`:**

| Pass | Implementation | Symptom if missed |
|---|---|---|
| Font subsetting | `collect_glyph_usage` in `font.rs` | Grouped text renders with no font |
| XObject registration | Image collection in `write_pdf` | Grouped images vanish |
| Link annotations | Allocation, page assembly, and dictionary writing in `write_pdf` | Grouped hyperlinks are dead |

These failures appear **only for grouped content**, so the mitigation is one
helper in `oxml-layout` that flattens groups and accumulates the transform:

```rust
pub fn walk(elements: &[PositionedElement], f: &mut impl FnMut(&PositionedElement, &Transform));
```

All three passes use it. Image and annotation resources use the callback's
depth-first leaf ordinal, which recursive content emission matches. Link
rectangles use the accumulated transform before conversion to PDF page
coordinates. Each pass has an explicit nested-target regression test.

The same walker recurses through `MarkedContent` without changing the
accumulated transform. Word pagination wraps exact emitted leaves in this
container. Empty no-glyph carriers produce no marked content. PDF collection
and field-substitution passes recurse into it, and compatibility assertions
that inspect leaf elements do the same.

## Two remaining defects to fix

All are forced by pptx, and all improve rdocx:

| Defect | Location |
|---|---|
| `dash_pattern: _` means dashes are ignored in **all** PNG output today | `raster.rs:73` |
| Images keyed `Im{page}_{elem}`, no deduplication, and the full font dictionary is written into every page | `writer.rs` |

The last one matters at deck scale: a 200-slide deck would embed the master's
logo 200 times.

## The PDF backend

Word provenance layouts expose immutable form fields alongside the ordinary
page paint. Each field retains its current value and source identity data. A
fragment records a zero-based physical page, an axis-aligned rectangle in
top-left points, the resolved font and the final leaf indices that paint the
value or its placeholder. Actual placed line bands and advances determine
the rectangles. Transforming a frame, cell or page transforms those bounds.
A placed empty control uses its caret and a width of at most one em of the
available line, without adding static paint. A repeated section or table heading has its own occurrence, even when
a table repeats in two columns on the same page. Split fragments of one
body occurrence stay together for fillable-export refusal. The ordinary PDF writer is unchanged.

A case-sensitive signature marker on a supported empty text control uses the
nonblank suffix as its field name and produces one unsigned signature widget
with a normal appearance. The field carries no signature value. An empty
inline widget uses the original logical layout caret and its associated
page leaf for reading order. That association leaves ordinary paint intact.
Marker checks use the selected and placed Word source, including flowing
notes and text boxes. Unreferenced definitions and hidden revision content
are outside that selection.

Opt-in AcroForm rendering converts each complete placed occurrence to a page
widget. Split occurrences refuse with their one-based physical page numbers.
Widget endpoints must be finite. The derived appearance width and height
must be finite and positive in the writer's coordinate representation.
The widget appearance owns the value. The writer filters only the final paint
leaves named by the placement, retaining group geometry and unrelated paint.
The field uses a separate complete static TrueType face with editable or
installable embedding permission. Its Unicode cmap, CID-to-glyph map and
widths describe the encoded character coverage. Text field values and choice
strings retain their Unicode PDF text representation independently of the
appearance font codes. The initial appearance uses the layout engine’s
multilingual shaping and visual line order with the selected field face. A
multiline-capable field with one current source line fits that text horizontally
when soft wrapping would put a second line outside its widget. The field
value retains logical character order. Date formats remain passive catalog XMP data keyed by
the corresponding PDF field name. Archival output declares the extension
schema and emits explicit widget appearances. Tagged output associates each
widget with its own Form element and its annotation parent-tree key. Static
paint before and after a suppressed value keeps separate marked-content
references under the same logical owner when the Form falls between them.
An empty widget's explicit reading-order anchor identifies a boundary before
or after an original page paint leaf. The writer resolves the boundary and
its marked owner before filtering so a removed leaf does not shift the Form
past retained paint. Positions tied at one boundary keep field order.
An anchor cannot accompany value leaves or point outside the original page.
A tagged page with marked paint requires an anchor for a widget with no value
paint. When the page emits no marked content, unanchored widgets follow page
order in the structure tree. Each list item containing a Form in its
structure subtree publishes its direct marks and semantic children in its
list body. Direct stream tags and page parent-tree entries identify that same
body. On tagged widget pages, nested layout mark boundaries split into
sibling marked-content runs under their nearest semantic owner. An empty
nested mark still separates the surrounding runs when its Form occupies
the boundary. Transform and opacity groups remain intact. A blank or absent tooltip omits
the field tooltip key and uses the stable field name as the Form description.

Each owned font ID identifies exact source bytes, a selected collection face,
variation coordinates and synthesis policy. Matching static style faces take
priority. Variable bold selects weight700 within the declared limits. Regular
preserves the declared default, including Thin CJK defaults. Genuine italic
faces precede usable ital or slnt axes. Metrics, advances, shaping and backend
outlines consume the same selected instance. These additional `FontData`
fields require external pre-1.0 struct literals to name the instance metadata.

`render_to_pdf_checked` prepares every contributing selected font before the
writer allocates output. A missing font or failed selected instance returns
`MissingEmbeddedFont`, without a partial PDF or a default-instance substitute.
Unused loaded fonts do not cause refusal. The legacy byte-vector
`render_to_pdf` signature remains and returns an empty vector on preparation
failure. Archival preflight adds its profile restrictions and shares the
prepared map. Normal output does not acquire archival paint restrictions.
Variable subsetting instances the selected outlines and records matching
widths and Unicode mappings while keeping font names truthful.

Synthetic bold paints centered fill and stroke at1/24em with round joins and
caps. Synthetic italic applies a12-degree shear about the run baseline.
Synthetic painting preserves shaped advances and expands only the private ink
bounds. PDF text matrices and scoped paint operators implement these shapes.

**One global CTM instead of a per-element flip.** Emit `q 1 0 0 -1 0 H cm` once
at the top of the content stream, then write everything in top-left, y-down
coordinates so group transforms compose naturally.

- Text: `Tm` becomes `[1 0 0 -1 x y]`, the negative `d` cancelling the outer flip
  so glyphs stay upright. Mathematically identical output.
- Images: `cm [w 0 0 -h x y+h]`. The `y+h` translation preserves the original
  image rectangle after PDF matrix concatenation.
- Link annotations live in `/Annots`, not the content stream, so that code is
  untouched.

**This is the single highest-risk change in the plan.** Gate it on golden-PNG
diffs of the existing `samples/` corpus, comparing **pixels, never PDF bytes**,
because the operator stream legitimately changes. Land it as its own reviewable
commit before any pptx code exists. The reviewed Poppler 26.01.0 baseline
contains four stroke-antialias pixel changes across `invoice` and `quote`. The
other five samples remain exact, and normal check mode requires exact equality
against that reviewed baseline.

**Font resource names are dense.** The `/Font` dictionary and every `Tf`
operator use one private map from layout `FontId` to `F0`, `F1` and so on,
assigned in first layout-font order over the prepared fonts. The numeric
`FontId` stays a reference into the layout's own font data. Source selection,
including the last duplicate source, the first error and the duplicate
reference allocation of the old writer, run unchanged before naming. An unused
invalid source causes no error and its `FontId` gets no name. An invalid
duplicate source shadowed by a valid last source of the same `FontId` causes
no error either. That `FontId` is named, and the name binds the valid last
source.

**One XObject per exact image identity.** The writer publishes one image
XObject, and one soft mask when the image has alpha, for each identity: the
exact encoded bytes, the declared MIME and the decoder route those two select.
`MediaId`, relationship, dimensions and decoded geometry never decide
identity. Each entry holds the layout's own shared encoded `Arc`, so no walk
loan escapes. A digest bucket index finds candidates. The same `Arc` matches
without a byte comparison, and otherwise a full byte comparison decides. If
a bucket reservation declines, the whole index is dropped and every later
lookup searches all entries in order, so a decline never causes a duplicate.
Every occurrence keeps its own `/Im` name, placement and paint, and maps to the
first successful owner. Entries and references keep first successful
occurrence order. An invalid image installs no identity and is decoded again
at each occurrence, with the old omission. The serial walk, the window
creation-failure fallback and the last unpaired occurrence look up before
decoding. A window pair keeps the two-job window schedule, decodes both members and
looks up in the original serial consumer, so a repeat inside a pair still
decodes. Output is the same in every mode.

**Qualified PNGs keep their own stream.** After the ordinary decoder accepts a
PNG, a private proof checks the exact container: signature, one 13-byte IHDR
with 8-bit grayscale or RGB, standard methods and no interlace, consecutive
IDAT chunks and an empty IEND that ends the bytes. It inflates the whole IDAT
stream with a checked Adler-32 into a buffer one byte longer than the expected
rows, requires every input byte consumed and exactly the expected output, and
reconstructs every row, filter 0 to 4 only, to compare it with the ordinary
decoded pixels. Only then is the unchanged IDAT written with `FlateDecode` and
the PNG optimum predictor, so the pixels are exactly the old ones. Alpha,
palette, Adam7, ancillary chunks, loose filters, trailing data and any
declined reservation take the old raw compression path. The PNG predictor
proof requires 8-bit grayscale or RGB, so 1-bit, 2-bit, 4-bit and 16-bit
PNGs decoded by the ordinary decoder take the raw compression path. No new
refusal or size limit is added. The proof runs on the caller when an entry is published, and a
qualified image forms no colour and alpha compression pair. JPEG pass-through
is unchanged.

**The writer is reproducible.** One layout produces one byte sequence, every
run and every process. It carries no creation date and no file identifier, and
every container it iterates to produce output is ordered rather than hashed:
the prepared fonts and their references by `FontId`, the glyph to Unicode table
by glyph id, and a page's image XObject names by element index. This is stated
rather than assumed because it was not true until S43. Three hashed maps were
iterated to write the file, so the same document wrote a different `/Font`
dictionary order, font object order and ToUnicode CMap line order on every run,
with no visible difference and no failing test.

Two writes of one document cannot detect that, since they reuse the same map
instances. The regression builds two documents and compares their bytes.

**The text layer follows what each glyph draws.** A `GlyphRun` carries its
glyphs and its text but not the shaper's clusters, and a ligature draws several
characters with one glyph, so pairing them by index shifts every later glyph.
The writer reads the pairing from the font instead. A glyph draws the next
character when the cmap gives it that character, and the next few when a GSUB
ligature joins their glyphs into it, so the Carlito `ti` or `ffi` of a Calibri
document extracts as its characters. Glyphs the font explains neither way share
the characters up to the next glyph it does explain, looked for within 16
glyphs and characters. When there is none, an unexplained glyph takes one
character by position, which keeps the pairing linear in a run the font
explains nowhere. A plain run has no `ActualText`, so there a glyph that draws
none of its group's characters by itself adds no ToUnicode text rather than
repeat a character another glyph carries, and neither does a glyph left after
the run's last character. A rich run's clusters give their characters to their
glyphs the same way, so no character of a cluster is lost. In a rich run, a
glyph that draws none of them by itself, such as the dots an Arabic font draws
apart from their letter, repeats the text of its cluster, which the run's
`ActualText` covers, so every glyph of a rich run maps to Unicode. The
ToUnicode CMap holds one entry per glyph for the whole font, so a glyph that
draws different text in different places keeps its strongest pairing, a GSUB
ligature first, then the cmap, then an inferred pairing. The ligature comes
first because one glyph can be both, as the Carlito `fi` ligature and U+FB01
are, and one literal U+FB01 must not turn every `fi` of the document into
U+FB01.

When `LayoutResult::structure` is present, the writer emits deterministic
`BDC` and `EMC` pairs with page-local MCIDs, `/StructParents`, one parent number
tree, `/StructTreeRoot`, `/MarkInfo`, an undetermined `/Lang`, and accessible
document title preferences. PDF/UA identification metadata is present only
when shown text contains no `.notdef` glyph. Word roles lower to headings,
paragraphs, nested `L` and `LI`, `Table`, `TR`, `TH`, `TD`, and `Figure`.
The PDF layer inserts the required `LBody` beneath each list item without
changing the backend-neutral tree. Informative figures carry source `/Alt`.
Table headers carry column scope. Decorative drawing and border paint emits as
artifacts. Malformed public structure graphs are rejected, and their marked
children recurse without BDC or orphan MCIDs. A result with no structure
retains the byte-compatible untagged path.

The explicit archival path accepts `PdfOptions` with either PDF/A-2b or
PDF/A-3b. It preflights every used font, the complete structure graph, link
actions, and colour components before allocating output. A failure returns a
named `PdfError` and no partial bytes. A successful write adds deterministic
PDF/A identification XMP, a deterministic file identifier, and one sRGB2014
output intent. Tagged input uses the same structure writer and combines PDF/A
and conditional PDF/UA identification in one metadata stream. The ordinary
`render_to_pdf` path does not allocate these objects and remains byte-identical.
PDF/A-3b does not add an associated file unless a later explicit API supplies
one.

`Path` is `m`/`l`/`c`/`h` followed by `f`, `f*`, `S`, `B` or `B*` by supported
fill, stroke and rule. Stroke state uses `w`, `J`, `j`, `M` and `d`. `Group` is
`q`, `cm`, optional clip via `W n`, optional `/GS gs` for opacity, recurse,
`Q`.

**Gradients** use `/Pattern cs /P scn` for fills and `/Pattern CS /P SCN` for
strokes. One private registry pre-scans path paint in depth-first order,
allocates one deterministic pattern per gradient occurrence, and gives each
page only the pattern names that it uses. A type 2 pattern dictionary composes
the accumulated element transform with the global page flip in `/Matrix` so
the gradient rotates with its shape in the same top-left coordinate space as
the path. It references a type 2 axial or type 3 radial shading and a **type 3
stitching function over type 2 exponential functions**, one per stop interval.
Stops are sorted and clamped, and the last stop at a repeated offset wins.
Single-stop gradients degrade to a solid at build time. **Stop alpha needs a
luminosity soft mask and is out of scope for v1**. The PDF fallback composites
each stop over white and emits opaque DeviceRGB values.

**Alpha** uses one document-wide `/ExtGState` per distinct normalized value.
Each state sets both `CA` and `ca`, and each page references only the states its
elements use. Text, lines, rectangles, solid paths, and group opacity share the
same private registry. A path whose fill and stroke alpha differ repeats its
geometry so each paint operation selects the right state.

## The rasteriser

Raster output uses one recursive renderer carrying the accumulated
`tiny_skia::Transform` and current clip mask. A group pre-concatenates its local
transform, intersects its optional path clip with the parent mask, and draws
children in order. Non-opaque group content is composited through one scratch
pixmap so overlapping children receive group opacity once rather than per
primitive.

Backend-neutral path commands map to `PathBuilder`, with non-zero and even-odd
fill rules passed to `fill_path`. Solid, linear, and radial paint can fill or
stroke paths. Gradient geometry follows the accumulated transform, and a
non-extended gradient domain is clipped before painting. Line and path dash
arrays use tiny-skia's phase-zero stroke dash support. Page background paint is
drawn over the white default before page elements.

Tile paint is not rendered by the raster backend. Picture tiles are different.
`rpptx-render` lowers them to bounded row-major image elements before the
shared backend sees them. The raster backend supports the neutral outer-shadow
group effect. It renders the composited group subtree to a transparent layer,
uses the layer alpha as the shadow silhouette, applies a deterministic
device-scale box blur, offsets and tints the result, then composites the
unchanged group content above it. Resolved colour alpha is part of the shadow.
Group opacity applies once to the shadow and content together. The PDF backend
renders `OuterShadow` and `GaussianRectShadow` into bounded Flate-compressed
RGB+`/SMask` XObjects beneath group children (preserving slide axes when
`GaussianRectShadow` sets `rotate_with_shape: false`), while ignoring
`LinearOpacityMask` in unchecked output.

The PowerPoint exact solid rectangle path can select a separate finite
Gaussian effect. It uses authored radius divided by three as the standard
deviation, integrates opacity over the two rectangle axes at pixel centers,
and bounds allocation and iteration by the destination page. Zero blur
keeps crisp coverage. The resolved offset follows the shape rotation when
authored and otherwise keeps slide axes. Raster and SVG consume the same
finite physical support and tint the shadow once. SVG multiplies two bounded
axis opacity profiles before the outer wipe. Existing neutral
box-blur raster and SVG shadow behavior remains in place for other shapes.

Raster glyph outlines apply the selected face coordinates before painting.
Stroke construction operates in point-space geometry, with the same synthesis
width, round joins and caps and baseline shear as PDF. Independent outline and
analytic rectangle controls distinguish paint geometry from advance metrics.

## Optional two-job export window

The default-off `oxml-pdf` `parallel` feature lets the PDF writer and the
rasteriser run some pure jobs of a completed layout on one worker. Layout,
pagination, shaping, field evaluation, font discovery and resolution and
PowerPoint slide lowering stay sequential before any job. Feature off, every
wasm32 build and a host reporting at most one available thread take the
complete ordinary sequential route.

A window is one caller job and one worker job. The later job runs on a scoped
worker with a requested 2 MiB stack, the earlier job runs on the caller, and
the worker is joined exactly once. No second worker and no next pair start
while a later result is held, so at most two jobs are active and at most one
later result is pending. A last unpaired job runs on the caller. Worker
creation failure happens before either job starts and replays the pair on the
ordinary sequential route.

| Stage | Job | Pairing and serial frontier |
|---|---|---|
| Font preparation | Source lookup and complete `prepare_font` with its own exclusive `FontUsage` loan | Adjacent used FontIds in BTree order. Each successful font is inserted before the next outcome is selected. All preparation precedes PDF allocation |
| Font stream compression | Existing level 6 zlib compression | Subset and ToUnicode CMap of one font. The subset stream is written before the CMap outcome is selected |
| Image decode | Complete `decode_image` | Two nonempty occurrences of one direct page, a page with no group or marked content whose nonempty images sniff as PNG or JPEG. Other pages keep the walker. References are allocated on the caller only after a successful decode |
| Image pixel compression | Existing level 6 zlib compression | Color and alpha of one non-JPEG entry with a soft mask. The color XObject is written before the mask outcome is selected. JPEG stays pass-through |
| Page content | Complete `build_page_content` and compression | Adjacent flat pages, whose content has no group or marked-content container. A page with either container builds on the caller, so the fixed worker stack never adds recursion depth. The earlier page's stream, dictionary, resources and annotation references are written before the later outcome is selected |
| PNG and JPEG raster | Complete page rendering and existing encoder | Adjacent selections in caller order whose pages have no background and only filled rectangles, lines, text runs and empty or PNG/JPEG images |
| Legacy all-pages PNG | The existing per-page operation | Adjacent direct pages. An omitted earlier page is normal progress |

The single-page PNG wrapper and TIFF container output stay sequential.
`render_pages` validates the whole request once before any job, in the
existing error order. Workers never allocate PDF object IDs, write the PDF or
share mutable writer, font manager, document or binding state.

Outcomes follow original source order. An earlier ordinary error wins over a
later error or panic, and the later result is dropped unpublished. An earlier
panic resumes after the join. A later panic resumes only after the earlier
computation and its original serial consumer succeeded. Exported bytes, object
numbering, resource names, page order and checked errors are identical with
the feature on and off. Actual allocation failure keeps its existing channel.
A dropped later panic can still print through the process panic hook.

## The SVG backend

The private `rdocx` SVG backend consumes one zero-based page from an immutable
`LayoutResult`. It shares the normal and deterministic Word layout caches with
PDF and raster, does not re-layout or mutate the source document, and returns
`None` for an out-of-range page. The root uses point dimensions and the page's
top-left, y-down view box. A white page default precedes any authored
background.

Lowering is recursive through groups and marked content. Child order, affine
composition, local clips, opacity, paths, rectangles, lines, images, links,
paint, and effects stay in traversal order. Definitions use deterministic
depth-first identifiers and contain only used resources. Images and font bytes
are embedded as base64 data URLs, with no scripts, network references, ambient
font lookup, or filesystem references. Links accept relative targets and the
reviewed `http`, `https`, and `mailto` schemes only. XML-invalid text or
attribute scalars are diagnosed and cannot enter the document.

Text remains searchable `<text>`. Each used layout `FontId` receives one stable
synthetic family backed by its exact selected font bytes. A selected TTC face
is extracted as a bounded standalone SFNT with checked table spans and
checksums. Invalid faces are diagnosed without parser arithmetic overflow.
Scalar positions use cumulative shaped advances only when scalar and glyph
counts agree and every supplied glyph matches that scalar's nominal selected
cmap glyph. Complex shaping retains Unicode text, constrains total advance,
and emits one positioning approximation diagnostic. Embedded definitions and
text explicitly freeze the selected physical face's registered defaults for
`wght`, `wdth`, `ital`, `slnt` and `opsz`, then overlay selected coordinates
once. Other explicit selected axes remain. These declarations prevent CSS
weight, width, style and optical sizing from changing the selected instance,
including a default weight100 face with no nondefault coordinates. Static
faces retain their original declarations, and layout font bytes and stored
coordinates remain unchanged. Synthetic bold uses explicit stroke and
synthetic italic uses baseline-relative geometry, preserving full
precision for their paint constants. Missing fonts are diagnosed at exact
first use while deterministic definitions remain ordered.

Solid and gradient paint share the backend-neutral stop normalization rule.
Tile paint remains diagnosed because its carrier has no media bytes. Outer
shadows use one user-space filter whose independent shadow branches merge below
the unchanged source. Local clipping applies inside the filtered source so it
does not clip the outer shadow. Invertible transforms derive exact page-mapped
filter bounds. Singular transforms retain effects when supported geometry
proves conservative bounds, including mitered strokes and shadow extents. A
singular subtree containing nonempty text keeps the searchable source and its
siblings but omits the unprovable effect with one stable path diagnostic.
Non-uniform or skewed transforms retain the SVG blur and diagnose its
anisotropic difference from the raster backend's average-scale isotropic blur.

Existing layout diagnostics precede SVG diagnostics. Lowering diagnostics are
path-specific and follow element traversal, so unsupported paint, effect, link,
font, or text content never silently drops a supported sibling.

## Preset geometry

| Option | Cost | Coverage | Verdict |
|---|---|---|---|
| Hand-write the top ~20 | 1-2 days | ~85 percent by frequency, but the tail is *visibly broken* | insufficient |
| Generate from the official ECMA-376 shape definitions | 4-6 days | 187 preset shape definitions | **chosen** |
| Port LibreOffice's table | 2 days | ~100 percent | **rejected: MPL-2.0 file-level copyleft, incompatible with MIT OR Apache-2.0** |

**The decisive argument is that the marginal cost over hand-writing is near
zero**, because `a:custGeom` uses the identical guide and path machinery. The
evaluator gets written either way, so the presets become data rather than code.
Presets additionally carry the `<a:rect>` text rectangle needed to place text
inside non-rectangular shapes.

Presentation connectors reuse these generated definitions. `line` and
`straightConnector1` produce a single open segment. Bent and curved connector
presets retain their adjustment values and produce the generated ordered line
or cubic commands. Their direct stroke, dash, and endpoints use the normal
shape lowering path. A horizontal or vertical connector may collapse one
extent to zero. Its finite path and stroke remain visible rather than being
dropped as an empty shape.

Mechanism: an offline generator under `tools/gen-presets/` emitting a
**checked-in** generated file. Not a `build.rs`, because checked-in generated
code gives reproducible builds, no build-time XML dependency, a clean
`cargo publish` and a reviewable diff.

The only permitted generator input is the official
[ECMA-376 fifth-edition Part 1 archive](https://ecma-international.org/publications-and-standards/standards/ecma-376/),
downloaded as `ECMA-376-1_5th_edition_december_2016.zip`. The source inside it
is `OfficeOpenXML-DrawingMLGeometries.zip/presetShapeDefinitions.xml`. It has
187 preset shape definitions and SHA-256
`2f7c868d857c1e3c4b5a6068759fe0e07d77ad58377a6618d1b02ba3507b6939`.
The generator refuses a different count or digest. The ECMA source lists `upDownArrow` twice and omits `upArrow`. When that name is absent, the generator inserts the published `upArrow` definition, including adjustment defaults `50000` and `50000`. The checked-in table then contains 187 generated names. The source digest, the direct definition count of 187, and the 186 unique source names stay unchanged.

The [Ecma software policy](https://ecma-international.org/policies/by-ipr/ecma-international-policy-on-submission-inclusion-and-licensing-of-software/)
identifies XML data sets as source code and makes software incorporated in a
standard available under its three-clause BSD licence. F-090 must retain the
Ecma copyright notice, the three licence conditions, and the disclaimer beside
the checked-in generated output. The repository remains MIT OR Apache-2.0, with
the ECMA-derived table carrying its own third-party notice.

LibreOffice's preset table must not be used as generator input because its
MPL-2.0 file-level copyleft is outside this repository's licensing model. If
the official archive, exact count, exact digest, or required notice cannot be
reproduced, the fallback is deriving the table from the specification text.

Fallback for an unknown preset, in order: use `a:custGeom` if present, otherwise
emit the bounding rectangle **and still lay out the text inside it**, recording
a diagnostic. The invariant is *never lose a shape, never lose its text, only
ever lose its silhouette*.

Zero-radius custom or preset geometry arcs when both radii are zero
(`width_radius == 0.0 && height_radius == 0.0`, such as `roundRect` with
`adj=0`) flatten to an empty segment list, single-axis-zero arcs preserve
their straight chord and endpoint advancement, and negative arc radii remain
invalid. Line join parsing accepts `<a:miter lim="0"/>` and preserves zero on
round-trip while negative miter limits remain malformed.

## Text in a shape

Slide text is not flow text. It is a fixed box with anchoring, insets, optional
wrap, and autofit.

`line.rs` moves to `oxml-layout` and is decoupled from its four docx imports
(`CT_TabStop`, `ST_Jc`, `ST_TabJc`, `ST_Underline`) in favour of owned types,
with `LineSpacing` replacing the stringly-typed `line_rule: Option<String>`, and
one new behaviour: `wrap: false` never breaks except on an explicit break.

The algorithm: resolve `a:bodyPr`, compute the content box from the preset's
text rectangle minus insets, resolve each paragraph through the nine-level
chain, build inline items, stack lines from the box top, then anchor.

Every shaped segment carries the selected font's ascent, descent, and `hhea`
line gap. PowerPoint single spacing is 1.2 times the largest effective run point
size on the line, for every font whatever its ascent, descent, and line gap.
Omitted line spacing is single spacing, percentage line spacing multiplies it,
and exact point spacing remains exact, including when it is smaller than the
glyph box. Percentage paragraph spacing before and after is a share of the same
single spacing.

Complex text enters shared layout as one paragraph-wide logical sequence.
Coverage and script boundaries select deterministic fonts before HarfRust
receives explicit script, language, and direction. Script identity separates
Latin, Arabic, Hebrew, Devanagari, Thai, Han, Hangul, and Kana, because each
needs its own shaper feature set. Hangul and Kana are never folded into Han,
which would silently change how existing Han text shapes. UAX 14 supplies line
break opportunities over the whole paragraph, so a word split across runs does
not break where they meet, and a word boundary before a comma, a space, or the
hyphen of a compound is not one. ICU word boundaries add opportunities inside
Thai and other complex-context scripts, shared punctuation rules protect CJK
line edges, and language-specific Liang dictionaries supply conditional hyphens.
Spaces before an opportunity, U+0020 only as UAX 14 classes them, hang past
the end of a line instead of wrapping it: on its visual right in left-to-right
text and on its visual left in right-to-left text. They do not count against
the width the line must fit, and Word and PowerPoint alignment and
justification leave them out. Fitting never divides a shaping cluster. After fitting, UAX 9 reorders each completed
line for painting without rewriting its logical text or source spans.
PowerPoint transports resolved paragraph direction beside the established
resolved-slide model. Its facade supplies that sidecar to the renderer, so an
explicit DrawingML direction also controls numeric and Latin text on both
sides of a forced line break.

A separator stored inside one `a:t` is drawn as PowerPoint for Mac draws it.
Each line feed and each carriage return breaks the line as an `a:br` does, so
a CRLF pair leaves an empty line. U+0085, U+2028 and U+2029 show as a space.
No Unicode paragraph separator therefore reaches the bidi pass, which reorders
each line within one paragraph. A text layout failure names the slide and the
shape's position in draw order, inherited layout and master shapes included.
Slide text layout as data names the shape id instead.

In ordinary direct body w:t content, each literal U+000A shapes as a
single U+0020. This preserves the source scalar span and serialized
linefeed. Paragraphs with hyperlinks keep their existing projection.
An explicit Word line break still advances to the next line. When a malformed
producer emits unescaped `<w:p>...</w:p>` markup directly inside `<w:t>`,
layout recovers and expands the embedded paragraphs while XML serialization
preserves the original text verbatim and XML-escaped `&lt;w:p&gt;` remains
literal text. Comment anchor positioning tracks per-item offsets across tabs
and forced breaks so anchors before a page or line break stay on the line
preceding the break rather than moving to a post-break sentinel line. Tracked
comment balloons place the right markup band 9.0 pt past the unscaled text
right edge with a 257.2 pt unscaled band width and 9.0 pt right margin, inset
cards 22.33 * scale from the band left and 4.55 * scale from the band right
with 4.55 * scale horizontal text padding, emit numeric-only labels when
`w:initials` is absent or blank, fall back to the document theme minor Latin
font or Aptos when no run or default font is declared, project comment
paragraphs in accepted view so `<w:del>` runs are omitted, preserve interior
blank comment paragraphs, and paint authored run color, underline, and
strikethrough on unresolved balloons.
Tracked inline drawings (`<w:ins>`, `<w:del>`, `<w:moveTo>`, and `<w:moveFrom>`)
paint author-colored insertion underlines below the image baseline and deletion
strikethroughs across the image midpoint without changing the inline object
line extent.

Word uses the same paragraph-wide rich shaping and line path when a paragraph
contains Arabic, Hebrew, Devanagari, Thai, Hangul, Kana, or Han text. Adjacent
identically-styled runs meeting at an Arabic, Syriac, NKo, or Mandaic joining
boundary with no field or note metadata and compatible contiguous source spans
coalesce before shaping so cursive forms join intact across run splits while
style changes and non-Arabic runs stay separate. The Word
projection selects the effective direct, bidirectional, or East Asian language
value for each run and retains exact logical source intervals. Hangul takes the
East Asian language slot, which is where Word puts it, and the language table
claims every codepoint the script table calls Hangul, Kana, or Han, since a
character the language table skipped would inherit the preceding slot. A
paragraph on this path leaves the paragraph block cache, because the retained
size of a rich inline item cannot be bounded. Shared shaping still owns script
and coverage segmentation, clusters, offsets, and line fitting. Exact Word line
spacing places rich text on the Word baseline at 0.8 of the largest run em for
the line.

By default, other Word lines on the rich and Latin-only paths use the
Word metric policy. The Windows branch starts with the OS/2 Windows ascent
and descent plus external leading. An explicit request that resolves to its
own font uses the hhea ascent, negated descent and signed gap when their sum
equals the Windows ascent plus descent and both resulting line extents are
nonnegative. Word adds the signed gap above the baseline. A baseline outside
the line keeps the Windows split, preserving the single-face pitch.
Document-embedded aliases identify the embedded bytes. Caller bytes qualify
when the requested family appears in the selected face's OpenType family
names (IDs 1, 16 or 21). Byte-free aliases and substitutions use the Windows
split, including at the resolution cache ceiling.
A face that sets `USE_TYPO_METRICS` (`OS/2` `fsSelection` bit 7 `0x0080`,
including `OS/2` versions earlier than 4 such as `Cambria Math` when typographic
ascender is positive and descender is non-positive) is measured on
its typographic values. An Apple AAT face carrying a `morx` or `mort` table
with `USE_TYPO_METRICS` clear, valid `hhea` metrics (`ascender > 0`,
`descender <= 0`), and `hhea` ascender and descender matching `OS/2`
typographic ascender and descender uses its `hhea` ascent, negated descent, and
nonnegative line gap, matching Word on macOS while leaving divergent AAT faces
(such as Helvetica) and Windows, Office, and bundled fonts on the OS/2 Windows
branch. On macOS in system-font mode, file-backed Microsoft Office `DFonts`
faces whose `USE_TYPO_METRICS` flag is clear and whose `hhea` total is strictly
below `usWinAscent + usWinDescent` use their `hhea` ascent, negated descent,
and nonnegative line gap (matching Word on macOS for Book Antiqua, Corbel,
Wide Latin, Mistral, and Bell MT), while synthetic 3:1 placeholder `hhea`
faces (such as Baskerville Old Face), non-DFont system fonts (such as Symbol),
embedded faces, caller faces, and deterministic bundled mode remain on the
OS/2 Windows branch. Weight and style suffix stripping runs on non-comma font names and
single-comma PostScript weight/style forms (such as `Arial,Bold` or
`TimesNewRoman,Bold`) before `fontTable.xml` `altName` fallback so suffixed
family names keep their promoted weight and style, while explicit
`fontTable.xml` `altName` entries take precedence over multi-entry CSS
comma-list candidate parsing just as Word resolves them (with `altName` equal
to `Times New Roman` declined for mapped sans-serif families including Aptos,
Aptos Display, Aptos Narrow, Open Sans, Lato, Montserrat, Inter, Poppins,
Ubuntu, Source Sans, Noto Sans, and DM Sans). Single-weight symbol families (`Symbol`, `Segoe UI Symbol`, `Wingdings`,
`Wingdings 2`, `Wingdings 3`, and `Webdings`) suppress `synthetic_bold` to
match Word output. In system-font mode, unbundled sans-serif cloud families
prefer metric-matched installed faces before falling back to bundled fonts
(`Roboto` prefers `Arial` and `Helvetica` before `Carlito`, `Source Sans Pro`
and `Lato` prefer `Aptos` before `Carlito` or `Arial`, `DM Sans` prefers
`Carlito`, and `Open Sans` prefers `Avenir` and `Avenir Next` before `Carlito`),
with substituted web-sans `WordLineUnits` calibration applied in system-font
mode for `Roboto`, `Source Sans Pro`/`Source Sans 3`, `Poppins`, `Lato`,
`Open Sans`, and `DM Sans`, while
deterministic mode retains bundled font resolution unchanged. Actual
resolved faces advertising OS/2 codepage bits
17 through 20, for CP932, CP936, CP949 or CP950, instead use gap-free `hhea`
ascent and positive descent. Word adds fifteen percent of that extent above
and below the baseline independently, with no additional line gap. This is a
face classification, independent of font name, text script or requested Word
font slot. Old or truncated codepage tables and invalid `hhea` metrics keep
the existing fallback. The policy belongs only to `word_line_metrics`, leaving
shared metrics and shaping, and PowerPoint, unchanged. A single line of
deterministic Calibri or requested Carlito is therefore 2500/2048 em.
The baseline sits 1950/2048 em below the line top for substituted Calibri
and 1988/2048 em for requested Carlito. Arial and Liberation Sans take
2355/2048 em. Word's measured 1.0 em Stencil pitch from PR 225 remains a
known exception to the pitch model. The line takes the greatest ascent and descent of
its runs. A line with no run is a line of the font it carries: a blank
paragraph's mark, resolved through the style chain, and the empty line a break
leaves, of the nearest text before it. An inline picture or chart stands on the
baseline, and proportional spacing adds `line / 240 - 1` times the height of
the line's text only, so a picture keeps its own height. A line holding only
pictures takes that text height from its paragraph mark, is never shorter than
one line of the mark, and puts its pictures on its bottom. Exact spacing keeps
its own rule, at-least spacing takes the greater of the value and this single
height, and a paragraph re-broken around a floating object is measured again
the same way.

Producer-written fractional paragraph line spacing enters layout only after
exact normalization to its nearest integer twip, so it produces the same
geometry and raster bytes as that canonical integer input.

Word `w:bidi` selects the paragraph base direction and `w:rtl` selects the
direction of its exact logical run span. Start and end justification and
indentation resolve from that base direction, while physical left and right
values remain physical. Numbering markers participate in the same line-local
visual order and therefore remain on the leading edge. Directional levels are
intersected with language, script, font coverage, cluster, and source ranges.
Line fitting stays logical. UAX 9 L1 resets line whitespace before L2 produces
the painted item order. PDF `ActualText`, SVG text, diagnostics, selection, and
round-trip XML retain logical order.

`MultilingualGlyphRun` is the rich positioned output. It carries glyph ids,
x and y advances, x and y offsets, logical clusters, direction, and extraction
text. PDF paints those exact positions inside logical `ActualText`, raster
applies the same per-glyph coordinates, and SVG emits searchable logical text.
The PDF writer emits each rich run with one initial text matrix and relative
glyph placement. Each valid rich run carries its own logical text in `ActualText` at that run's
own text matrix, including a space span. Later words do not receive an empty
replacement for an earlier word. Paint order, glyph positions and ToUnicode
mapping remain unchanged. Inherited marked-content extraction text retains its
existing ownership through nested groups.
Legacy Latin remains on `GlyphRun` so existing output bytes do not move.
A PowerPoint line taller than single spacing puts its baseline three quarters of
the way down, or at the font's ascent share of the line when that is smaller. A
line no taller than single spacing puts its descent at the bottom of the line,
so it gives up space above the glyphs first, unless that lifts the baseline
above the same share. PowerPoint rounds baselines to whole points, which this
does not. A stored normal-autofit line-spacing reduction comes off the
percentage, and omitted spacing counts as 100 percent.

An empty paragraph shapes a zero-width metrics carrier from its resolved
`a:endParaRPr` style. Its line height and font-relative paragraph spacing use
that resolved font and size. Nonempty paragraphs continue to use their first
effective run. `cap="all"` transforms run and field text to Unicode uppercase
before script-specific font selection and shaping. Small caps applies the
selected physical face's `smcp` feature when an applicable substitution exists.
Otherwise lowercase graphemes use an explicit 80 percent uppercase fallback,
while original logical text and cluster ownership remain available to selection
and extraction (PowerPoint records a diagnostic when that fallback runs). Word
`<w:smallCaps/>` uses this same shared shaping path (with `w:caps` taking
precedence over `w:smallCaps`), preserves 100 percent nominal Word line height,
baseline placement, and uniform underline and strikethrough metrics, and keeps
exact-spacing multilingual baseline override gated on script and bidi runs. Word
text defaults optional OpenType `liga` and `clig` ligatures off unless enabled
through `<w14:ligatures>` in the style cascade (`docDefaults`, paragraph style,
table style, character style, or direct run properties, with `none` overriding
inherited values), while keeping required script ligatures (`rlig`, such as
Arabic Lam-Alef) active and leaving neutral PowerPoint shaping unchanged. A
paragraph with no visible text or field emits no bullet, but it retains its
empty line metrics.

Highlight paints the resolved owned colour behind its actual text spans.
Caps projection preserves selected physical bytes, face index, variation
coordinates, synthesis and contribution-aware font traces through both family
caches. It changes neither source text nor the caller-font selection contract.
Group paint applies child-coordinate scale, flips and rotation in DrawingML
order to text, paths, pictures and connectors. Unsupported affine composition
is diagnostic or a checked authoring refusal, never claimed native parity.


`a:bodyPr/@spcFirstLastPara` controls only the text body's edge spacing. When
false, including when absent, the first paragraph's `spcBef` and the last
paragraph's `spcAft` do not contribute to the stack. Interior paragraph
spacing remains unchanged. A true value applies both edge values normally.

Top anchoring uses no translation, centre uses half the spare content height,
and bottom uses all of it. These offsets remain negative when the complete text
stack overflows. With positive spare height, justified anchoring divides the
space between line boxes, while distributed anchoring uses equal line gaps with
half a gap before the first line and after the last. Both forms centre a single
line and leave an overflowing stack undistributed. Anchoring never adds a clip.

**Vertical text** is laid out horizontally in a same-centre transposed box and
wrapped in a `Group`. `vert` rotates the group 90 degrees and `vert270` rotates
it -90 degrees. `eaVert` and `wordArtVert` use the `vert` path.
`mongolianVert` and `wordArtVertRtl` use the `vert270` path. Unsupported upright
or WordArt stacking stays visible and records, respectively,
`east Asian vertical text rendered as rotated vertical text`,
`Mongolian vertical text rendered as rotated vertical-270 text`,
`WordArt vertical text rendered as rotated vertical text`, or
`right-to-left WordArt vertical text rendered as rotated vertical-270 text`.

**Bullets** become marker inline items, with `marL` and `indent` mapping onto
the existing left and hanging indent support. The marker font, colour, and
point or percentage size resolve independently. An omitted value uses the
paragraph's first effective run style.

Automatic numbering keeps one counter per text body and list level. The first
automatic paragraph at a level uses `startAt`, and the next paragraph at that
level with the same scheme increments it. Returning to a shallower level resets
deeper counters. A scheme change, character bullet, or paragraph without a
bullet resets the affected level. The renderer formats `arabicPlain`,
`arabicPeriod`, `arabicParenR`, `arabicParenBoth`, `alphaLcPeriod`,
`alphaUcPeriod`, `romanLcPeriod`, and `romanUcPeriod`. Any other schema scheme
uses a visible `arabicPeriod` marker.

The Wingdings trap is handled before font resolution. `a:buChar` U+F0B7 maps
to the visible Unicode bullet U+2022 instead of passing through the Wingdings
to Symbol alias as a private-use codepoint.

A Word `w:sym` carries the symbol font's own code point, usually in the F020 to
F0FF private-use block. The renderer resolves the font named on the element
against that one character rather than against the run's family, so the
existing script-aware fallback replaces a family without the glyph. `w:cr`
emits a line break. `w:noBreakHyphen` emits U+2011, whose Unicode line-break
class is GL, so the hyphen is drawn without becoming a break opportunity that
U+002D would create. When the selected font face lacks a native U+2011 glyph
but covers ASCII U+002D, coverage checks accept the face without switching
fonts and shaping maps U+2011 to U+002D so glyphs and advance widths match
ASCII hyphen while preserving U+2011 logical text and non-breaking behavior. `w:ptab` aligns the following content left, centre or right against the section
margins or paragraph indents with its authored leader, wrapping to a new line
when the cursor has already passed the target stop. `w:softHyphen` is modeled and round-tripped
with no render projection, because the line breaker takes no discretionary
break input. `w:effect`, `w:noProof`, `w:webHidden`, `w:specVanish`, and
`w:oMath` are modeled, authored, and round-tripped with no visible render
projection, which matches what Word prints, and a test asserts the absence of a
pixel change so the classification cannot rot into an oversight.

Run colour resolution applies `w:themeTint` and `w:themeShade` over the
resolved theme colour through `rdocx_oxml::theme::apply_tint_shade`, unchanged.
Run font resolution prefers the explicit `w:rFonts` name over the theme
attribute for the same slot. Word prefers the theme attribute, so this is a
recorded deliberate divergence, reachable only on a producer document the
caller never edited, since setting either form through the facade clears the
other.

Which slot that is comes from the run's own characters. A character whose
codepoint settles its own script selects one of the four `w:rFonts` slots,
`w:ascii`, `w:hAnsi`, `w:eastAsia`, or `w:cs`, and ignores
`w:rFonts/@w:hint`. Every other character belongs to Word's ambiguous set, the
punctuation, symbols, digits, Greek and Cyrillic that belong to no script in
particular, and there the hint decides. That is what the attribute is for, so
classifying the ambiguous set by codepoint would leave it inert on exactly the
characters a document writes it for. Without a hint the seven-bit range keeps
`w:ascii` and everything above it takes `w:hAnsi`. When a run sets `w:rtl` or
`w:cs` with no explicit `w:rFonts/@w:hint`, the ambiguous pass defaults its
hint to `cs` so non-alphabetic runs such as RTL punctuation or digits resolve
through `w:cs` while alphabetic Latin letters still stay in `w:ascii`. Runs
resolving to the complex-script slot honor `w:szCs` (falling back to `w:sz`),
`w:bCs` (falling back to `w:b`), and `w:iCs` (falling back to `w:i`).

The slot boundaries are not the language-slot boundaries, because Word draws
Devanagari and Thai from `w:cs` while their language still comes from
`w:lang/@w:val`. They do agree about East Asian text, and the language table
claims the same set the font table does, since a character East Asian to one
and unclaimed by the other would be attached to the preceding slot and take
the wrong language.

One family is resolved per run, and when a run mixes characters covered by that
primary face with characters it cannot draw, text emission splits only the
uncovered spans onto a covering fallback face while keeping the covered spans
and run base metrics on the primary face. Only an alphabetic character claims a slot, so spaces,
digits, and punctuation take whatever the rest of the run takes. A run with no
letter at all has nothing to follow, so its own remaining characters decide
under the same consensus rule, after the `w:ascii` candidates among them are
dropped, since `w:ascii` is also what a disagreement gives. That is how a run
of East Asian punctuation or fullwidth digits reaches `w:eastAsia`.

A run whose alphabetic characters disagree keeps the `w:ascii` slot, because
preferring either half would be wrong for the other. Word draws the halves
from two different slots, so this is a known divergence, recorded under rule 5
of `.claude/skills/differential-testing.md`. It has three costs. A mixed Latin
and East Asian run keeps the `w:ascii` family for its East Asian half, and
resolving such a run through `w:eastAsia` instead would trade that for
breaking the Latin half, which is the more common shape. A run with no letter
whose remaining characters disagree, an ideographic comma beside an em dash,
loses `w:eastAsia` for its ideographic half the same way. And `w:hAnsi` is
reachable only by a run with no ASCII letter in it, since an accented word
almost always carries unaccented letters too and the two disagree. All three
costs are bounded by `w:hAnsi` and every other slot falling back to the
`w:ascii` family, so a run resolves to a named family either way. A run of ASCII
resolves exactly as it did before slots existed.

Each slot reads its own theme attribute, so `majorEastAsia`, `minorEastAsia`,
`majorBidi`, and `minorBidi` come from `w:eastAsiaTheme` and `w:cstheme`
rather than collapsing onto whatever `w:asciiTheme` named. During paragraph,
field, and annotation layout, `majorEastAsia` and `minorEastAsia` resolve
against the loaded DrawingML theme font scheme (`a:ea` when non-empty, or
`<a:font script="..."/>` for `Jpan`, `Hang`/`Kore`, `Hant`, or `Hans` selected
from `w:themeFontLang w:eastAsia`, then `w:lang w:eastAsia`, then unambiguous
Kana, Hangul, or Bopomofo script when the run text contains at least one
EastAsian/CJK glyph) whenever `w:eastAsia` is omitted and a theme is present.
Non-CJK punctuation and Latin runs on documents with an empty `a:ea` decline
supplemental EastAsia script fonts and keep their Latin family. Localized CJK
typeface names from theme supplemental fonts or authored runs map to their
installed Office equivalents in `oxml-layout`. Standalone `resolve_font_family`
(which takes only the Latin `Theme` summary) and `majorBidi`/`minorBidi` decline
inside the slot so a Latin typeface never outranks a family the author named,
falling through to `w:ascii`. `majorAscii`, `majorHAnsi`, `minorAscii`, and
`minorHAnsi` name `a:latin` and resolve normally, and a slot with no theme
attribute of its own falls back to `w:asciiTheme`, mirroring the explicit
fallback.

Declining inside the slot is what keeps the Latin face from outranking a named
family, not a refusal to use it at all. After both the character's slot and
the `w:ascii` slot have declined, a run whose only font property is one of the
four non-Latin references would otherwise lose its theme typeface for the
engine default, so the Latin typeface is the answer as a last resort. Full
resolution is therefore five steps: the slot's explicit family, the slot's
theme font, the same two for the `w:ascii` slot, then that last resort, then
nothing so the default applies.

`w:outline`, `w:shadow`, `w:emboss`, `w:imprint`, `w:bdr`, `w:kern`, and
`w:fitText` are modeled, authored, and round-tripped, and their render
projection is the remaining work on DOCX-032. `w:em`, `w:eastAsianLayout`,
`w:snapToGrid`, and `w:cs` render under DOCX-033.

**The section character grid.** A `w:sectPr/w:docGrid` of type `lines`,
`linesAndChars` or `snapToChars` puts line advance on `w:linePitch`, so a line
takes the whole number of grid rows its natural height needs, except when the
paragraph specifies exact line spacing (`w:lineRule="exact"`) or zero minimum
line spacing (`w:line="0"` with `w:lineRule="atLeast"`), which opts out of
grid-pitch snapping. The last two
types also add `w:charSpace` to every eligible advance of a run's own text, on
the same step that applies the run's own `w:spacing`. The stored
`w:charSpace` is a signed integer in 1/4096 point units. For example,
`-842` subtracts 0.20556640625 pt per advance. `w:linePitch` stays in twips.
A numbering marker, a `w:sym` glyph and a `w:noBreakHyphen` keep their own
advances. Ruby base and annotation geometry is measured independently of
the section character pitch. The `default` type and an absent grid use
ungridded advances. A run that sets
`w:snapToGrid w:val="0"` keeps its ungridded character advances. The direct
paragraph setting represents inter-line snapping and retains the horizontal
delta in the measured Word control. The unit correction preserves the existing
effective paragraph and line-pitch behavior. The grid belongs to the
section's body flow. Headers, footers and note text stay off the grid.

**The East Asian paragraph toggles.** `w:kinsoku` and `w:wordWrap` are modeled
and authored, and at their default on value the UAX#14 line breaker already
does what they ask: it refuses to start a line with East Asian closing
punctuation, refuses to end one with an opening bracket, and breaks a Latin
word only at a break opportunity. `w:topLinePunct` is modeled and authored and
defaults to off, which asks for nothing.
`w:autoSpaceDE` and `w:autoSpaceDN` are modeled, authored, and applied in Word
line layout (defaulting to enabled when omitted): each East Asian (Han,
Hiragana, Katakana, Hangul, or Bopomofo) transition adjacent to a Latin letter
(`w:autoSpaceDE`) or ASCII digit (`w:autoSpaceDN`) on the same line inserts
`0.25 * ea_font_size` on the preceding glyph advance without adding a trailing
gap across line wraps or next to punctuation. `w:overflowPunct` remains modeled
and authored without hanging punctuation, which is the remaining metric work
the DOCX-033 row records.

**`w:eastAsianLayout`.** One base-character advance is one em of the run's own
size, which is the character cell ECMA's two-lines-in-one fits a run into. It
is deliberately not the run's first shaped advance, because shaping returns
visual order and a run that begins with a space would collapse into the space.
`w:combine` compresses the run into one such advance, inside the bracket pair
`w:combineBrackets` names, drawn from the ASCII inventory every bundled face
carries. `w:vert` rotates the run 90 degrees within its line, so the run's own
line height becomes the advance it takes and its text length becomes the height
it needs, and `w:vertCompress` narrows that advance to one base character,
never widening it. A run that sets both this and `w:em` takes this, because
combining and rotating change the run's advance while an emphasis mark
decorates it, and `w:combine` wins over `w:vert` when a run sets both. A
combined or rotated run becomes one annotation group, so it keeps its source
provenance and loses its hyperlink annotation and note reference, which is the
limit an emphasis-marked run already carries.

Slide-number fields substitute the one-based `PageFrame` number before text
shaping and carry `FieldKind::Page` into the emitted glyph run. An untyped field
that the resolver normalized from an effective `sldNum` placeholder follows the
same path. Other fields retain their stored display text.

An external URI frozen on `ResolvedRunStyle` is copied into each shaped
`TextSegment`. The line emitter creates one `LinkAnnotation` for every laid-out
run fragment. The PDF backend's recursive leaf walk applies the complete nested
group transform to each annotation rectangle. Unsupported actions never create
an annotation, but their visible text remains in the line.

## Word first-line indent

`w:firstLine` and `w:hanging` are one property. `CT_PPr::merge_from` and
`merge_direct_ppr` assign both fields from a source layer when either is
present, so the absent sibling becomes `None`. The rule applies to numbering
level properties, direct paragraph properties, the `tbRl` vertical-text arm, and
the public, EPUB, and ODT paragraph projections. A more specific layer that sets
one half replaces the pair, matching ECMA-376 Part 1 17.3.1.12. A single `w:ind`
that carries both attributes keeps its stored values, and the line breaker keeps
hanging precedence for that same-element case. ODT run properties stay on
`CT_RPr::merge_from` and do not move when only `w:ind` changes. Twip unit
rounding is unchanged.

For example, numbering-level `left=1440, hanging=360` followed by direct
paragraph `left=0, firstLine=720` places the number 36 pt past the page margin.
Wrapped text starts at the margin because the direct first-line value clears
the inherited hanging value. When a paragraph receives its numbering solely
through a paragraph style, `docDefaults`, or table properties (no direct
`w:numId` or `w:ilvl` on the paragraph), the winning numbering level's `w:pPr`
merges immediately before the most derived style that binds `w:numId` or
`w:ilvl` (or before the style chain when bound by `docDefaults` or table
properties) so explicit indents on that style and its derived styles override
the level's indents, while direct paragraph `w:numPr` continues to merge after
the paragraph style chain and before direct paragraph properties.

Paragraph shading and paragraph borders enclose the paragraph's hanging first
line on the start side (`indent_left - hanging` for LTR, `indent_right -
hanging` for explicit `<w:bidi/>` RTL) independently of floating wrap
obstacles, and adjacent border grouping compares those effective box bounds. On
explicit `<w:bidi/>` paragraphs, `w:ind/@w:left` and `w:ind/@w:right` act as
logical start (visual right) and end (visual left) indents when
`w:start`/`w:end` are absent, `w:firstLine` and `w:hanging` adjust the visual
right edge through the first line's measure without shifting its visual left
edge, Transitional `w:jc="left"` and `w:jc="right"` act as logical start
(visual right) and logical end (visual left) just like `start` and `end`,
tab stops and implicit hanging tab stops resolve from the logical start edge
(`ind_right`, adjusted by `ind_first_line` or `ind_hanging` on the first line),
omitted `w:jc` defaults to right alignment, and the non-justified final
line of a justified RTL paragraph aligns flush-right.

## Word automatic text colour

Run colour follows the resolved inheritance cascade. An effective `auto`
colour, or no colour after inheritance, takes a contrast colour from the fill
behind it. A run without its own colour retains an inherited explicit or theme
colour. A nearer literal or theme selector replaces the whole inherited
`w:color` declaration, so an explicit run RGB or `auto` does not retain a
style's theme selector, tint or shade. This rule reaches ordinary runs, stored
field segments and generated styles through the shared model merge. Within
one winning declaration, a resolvable theme still takes precedence over its
cached literal fallback, and `w:themeTint`/`w:themeShade` apply the ECMA-376
0-255 byte convention (`0xFF` base colour, `0x00` white for tint or black for
shade) shared with shading and borders. Existing textFill precedence is
unchanged.
Black fills and dark navy fills produce white text, a light grey fill produces
black text, and an unshaded cell or paragraph produces black text. The fill is
the cell's resolved shading, including a paragraph shading inside that cell, and
a nested cell resolves its own shading rather than inheriting the outer cell.
Content-control paragraphs inside a shaded cell follow that cell. A body
paragraph follows its own paragraph shading. The split is the luminance floor of
the weighted channels at 156 out of 255. Explicit colours and theme colours keep
their resolved values. Native Word threshold calibration remains pending.

## Tables

PresentationML table paint keeps each stored `a:tr/@h` value. The painted row grows when wrapped text, a span, cell margins, or unwrapped vertical text needs more room than the current span. The extra height is added to the last row of that span while later cells are measured. Fills, borders, the table background, and text then use those grown offsets together. A short cell stays at the stored height. Wrapped vertical text does not grow when its longest oriented line already fits the current content height.

Table lowering derives cumulative row and column offsets from the resolved
active grid columns. A preserved historical table-grid change is inspection and
round-trip metadata and never participates in width calculation. Cell payloads
retain paragraphs and nested tables in source order. A nested
table resolves its own active grid, fills, borders, text, provenance, anchors,
and logical structure inside the owning cell content box.

Vertical merge groups match the exact starting grid column and grid span. A
continuation emits no content or paint. The restart paints across the resolved
row span and suppresses physical horizontal edges inside that span. Ordinary
cells establish row minima. Merge content grows the last non-exact row in its
span only when the complete content needs more room. Exact rows stay pinned
and clip overflow, while minimum rows may grow. Resolved cell margins define
the local text and drawing content box. A cell's own `w:tcMar` replaces the
table's `w:tblCellMar` edge by edge.

A horizontal border takes its own height between two rows, as it does in Word,
rather than being drawn over their content. The band above a row is the widest
resolved edge on that boundary, from the bottom edges of the row above and the
top edges of the row below, so a shared border counts once. The table's top
border is the first row's band, and its bottom border is a band the last row
adds below its content. A vertical merge has no edge where it continues. A
border is `w:sz` eighths of a point, and a `double` border counts three times
that, two lines and their gap. An automatic or minimum row height gains its
band above, and an exact height already includes it. Vertical merge growth
evaluates spans in ascending `last_row` order and credits interior horizontal
border bands between merged rows so shorter overlapping merges grow first and
interior border bands are not double-counted. Content starts below the
band and each horizontal line fills the band below its boundary. Vertical
borders do not shift the table or its content.

Borders are physical row or column segments rather than four strokes per cell.
The renderer maps every logical cell edge onto those segments and emits each
segment once. An adjacent-edge conflict selects the higher style-region
priority, then the wider stroke, then the deterministic side order top, left,
bottom, right. This keeps shared borders stable across merge origins and table
direction.

A table style's background (`a:tblBg`) fills the whole table box first. Each
table origin draws its fill over it, before its text. The table's unique
border segments draw after all cell fills and text so a neighbouring fill
cannot cover them. Table cells retain stored normal-autofit scale and line
spacing reduction in their resolved text. Shape-to-fit cannot resize an
independently owned cell extent and is not applied to cell rendering.

**Word shaping and positioned fields.** The effective run cascade resolves Word's
`w:kern` threshold against nominal `w:sz`, before superscript and annotation scaling.
An omitted threshold disables kerning. Ordinary Word spans retain explicit on/off
context through legacy Unicode shaping chunks, wrapping and automatic hyphenation.
Atomic list labels retain whole-marker shaping and grouping. Structural field markers
retain their synthetic zero-advance glyphs. Neutral and PowerPoint shaping defaults
remain separate from the Word producer.

Word generates a resolved numbering marker before converting ordinary runs.
A paragraph with no direct properties, runs or text can therefore carry visible
numbering inherited from document defaults, paragraph styles or selected table
styles. Empty text is not proof that a grid edit may consume that paragraph.
Checked consuming edits preserve this content by refusing an unproved current
context, without changing renderer cascade, list counters or marker shaping.

## Finite Word compatibility shaping and body metrics

Document permission is independent of the nominal kern threshold. A false
permission suppresses an explicit true request only for the actual initialized
Latin/LTR/no-language buffer containing ASCII letters and spaces with a letter,
and the actual selected static physical face. Complete checked GPOS/GSUB1.0 and
supported GDEF1.0 metadata must show an exclusive ordinary Latin kern feature,
noncontextual PairPos2 xAdvance-only positioning, directly or through one
Extension9, and only supported unrelated SinglePos programs. Every script,
language, feature, lookup reference and required-feature sentinel is checked.
GSUB kern/vkrn, shared lookup programs, devices, unsupported versions, failed
lazy children, AAT/raw kern and variable domains retain the old request.
Unrelated substitutions remain the backend's work. Both real shaping owners
use the exact text they pushed. Unknown metadata adds no new error.

Initial layout and reflow measure ordinary body paragraphs using the same
requested font identity as headers, footers, cells, notes and text boxes.
A deterministic 48 pt Calibri request resolves to a substitute. Its 45.703125 pt
baseline is within 0.10 pt of Word's recorded 45.80 pt. Requested Carlito on
the same bytes gives 46.59375 pt against Word 16.115.3's 46.56 pt.

The singleton script domain requires the whole main input to contain one
real direct no-pPr paragraph, one ordinary run and one ASCII-letter/space Text,
with no other body, raw, control, revision, related-story, note, drawing, grid or
background source. Geometry-only horizontal final sections and finite resolved
ordinary spacing are admitted. The final section may retain an exact canonical
Word page-size record, an exact canonical page-margin record with all seven
modeled fields, or both. Each payload must match the live typed geometry.
The renderer proves these records in place and leaves their source bytes
unchanged. The ODT projection uses the same proof before its strict typed
default Letter comparison.
Exhaustive finite run/mark property prototypes
allow only font slots/themes, sizes, nominal kern and the script declaration.
The run has effective superscript and a positive explicit nominal halfpoint
size. Its independently resolved unscripted mark has the same nominal size.

For the actual static selected face, positive bounded OS2 superscript YSize and
YOffset with zero XOffset yield checked integer halfpoints by floor of nominal
halfpoints times recommendation divided by units-per-em. Both quotients must be
positive and smaller than nominal. This is an intended finite engineering rule,
not a universal Word law. Early fallback shaping and font errors stay in order.
Only a complete late proof changes display size, rise and actual glyph metrics
before the mandatory final shaper. Missing optional evidence leaves old values.
The common line takes the actual nominal mark ascent plus gap and descent, with
Single natural height or the existing Multiple arithmetic association. There is
no fixed baseline, fitted offset, grid quantization, font substitution or XML
size rewrite. Positive wrapping is outside this whole-input domain.

Full body and actual-owner measurement use the same predicate and substantive
producer. Whole-input role is checked before cache lookup. Added owners or
obstacles remove permission, while detached value-equal clones stay old. A
failed positive ownership premise or body/measurement discrepancy blocks
qualification rather than becoming a successful fallback-specific comparison.

Native parity remains unqualified for three measured legacy compatibility
kerning/superscript cases, with maximum difference4.946208pt, and one exact
Word-saved line-number label3bottom edge at0.511225pt against0.5pt. Pending
S96.1 F-X290 owns only this user-approved four-case release carry. One controlled
mode15direct-enabled case passes, not every enabled or superscript case.
These observations do not change the effective threshold, source nominal sizes,
font identity, superscript or generated-number rules below. Preserve failed raw
measurements and all unaffected native/source/resource obligations. Historical
50instance recovery is separately owned by F-X289.

In mixed rich paragraphs, the actual plain computed-field producers retain their
own legacy factory contexts. The original eligible rich batch remains rich.
Checked source-order assembly assigns global span ordinals through the neutral
hidden `with_logical_index_and_legacy_shaping` operation. The old rich-shaped Latin
hyphenatable results retain their initial glyphs and acquire their former legacy
split, reflow and Text paint convention. Legacy carriers use former Text bidi
selection and plain word/whitespace tokenization, including internal trailing
spaces. They do not enter rich-only shaped-level rebuilding or hanging-space
ordinal comparisons. Genuine rich spans retain those rich behaviors.
Right, centre and decimal tabs scan trailing spaces and numeric prefixes only
for legacy carriers, using their own shaping context. Genuine rich spans keep
the prior opaque tab fallback, including generic default and explicit-kerning
nonlegacy owners.

Explicit legacy construction validates complete cluster coverage in the guessed
glyph order independently of layout bidi parity. It preserves both the glyph
payload and the layout levels. Default public construction and genuine rich
output retain parity-coupled validation. Legacy Word owners publish plain Text.
A contradictory legacy owner on a rich positioned field refuses replacement
rather than publishing an invalid MultilingualGlyphRun.

Private paragraph owners carry field-only paint policies beside the public layout
models. Checked emission records every field glyph leaf's exact tree path before its
source shaping context is erased. Subtree splices, permutations, wrappers and late
field expansion/removal move the companion with the actual glyph storage. Missing
ownership refuses layout. Raw and substituted page caches retain separate maps.
Legacy span cache admission additionally requires the actual private Word producer,
with exact policy/language identity and allocation charges. Rich, anchored and opaque
Group cache exclusions remain in force.

Stored field annotations retain an operation-local owner before cached runs split.
Only base-result glyphs carry field roles. Brackets, emphasis marks and other
annotation decoration remain non-field paint. The shared doc-hidden
`line::break_into_lines_with_opaque_origins` function returns the existing layout
lines and exact top-level Group/Figure input slots, captured through construction,
line flush and the actual rich bidi permutation. The Word consumer binds its
private annotation recipes through those slots. It does not match output text,
geometry or source spans to recover ownership.

Late field replacement regenerates the complete first annotation occurrence and
removes its continuation decorations in the current traversal order. Ordinary and
annotated fragments of the same owner share that transaction. Empty stored owners
retain an owned zero-width Group and empty qualified base leaf, including the
ordinary caret's exact or Word external-leading metrics. An empty final STYLEREF
removes the entire annotation root. Repeated table headers mint a private paint
scope for each actual repeat, including another column on the same physical page.
Split continuations share the scope and a new physical page resets it. Recipes,
origins, policies and repeat identities are part of retained equality and byte
accounting. Existing rich and Group cache exclusions remain in force.

Floating front drawings occupy a physical page layer after regular body and note
text. Table rows carry explicit behind/regular/front child intervals, preserving their
existing clips and transforms. Furniture retains its existing front priority. Late
endnotes insert at captured page boundaries before front paint. Line-number artifacts
move with their body band once. These composition rules do not claim native validation
for unsupported nested anchors or replace the retained native qualification gates.

**Word line numbers.** Generated section labels resolve document-default run
properties, the uniquely named `Normal` paragraph style and the uniquely named
`line number` character style once per layout. Primary names are trimmed and case
sensitive. Each role follows actual-ID basedOn edges of its own type and stops
at missing, cyclic, wrong-type or Word-ignored style IDs. Ambiguous or malformed
roles record bounded diagnostics and preserve the source. The nearest property
within each chain supplies that level. Non-toggle properties cascade in that
order. Document-default true dominates bold and italic, otherwise the paragraph
and character levels combine by XOR. Body direct formatting does not style labels.

The same private face, positive nominal size, weight and explicit kerning decision
drive label shaping, right-alignment width and painted glyphs. Missing size uses
11 pt. Invalid size or unavailable face paints no number while the logical
counter advances. Kerning is enabled by a present half-point threshold no larger
than the nominal half-point size. Public neutral pagination keeps its existing
9 pt default shaping and start interpretation.

Word numbering requires explicit countBy. Omitted countBy disables labels without
rewriting source. Explicit zero retains rendering compatibility as one. The
source start is a skipped count, so the first logical value is start plus one,
then countBy selects values. A wide private counter covers every parser-admitted
u32 start without a source clamp. Values beyond Word's documented range are
compatibility behavior rather than a native parity claim. Labels remain artifacts
on the recorded body baseline and follow the existing page/section ownership.

**Vertical Word text.** `w:tcPr/w:textDirection` and `w:sectPr/w:textDirection`
lower onto the same transposed box and `Group` rotation the shape path uses.
`lrTb` is the horizontal path, unchanged and with no group. `tbRl` and `tbRlV`
rotate 90 degrees, and `btLr`, `lrTbV` and `tbLrV` rotate -90. Upright stacked
East Asian text is out of scope, stays visible as rotated text, and records
`east Asian vertical text rendered as rotated vertical text`, which is the
fallback the shape path already documents. A rotated cell lays its content out
in the transposed box, so the measure runs down the cell. A row that declares a
height gives that measure exactly. An auto-height row has no height until its
content produces one, so the cell lays out unwrapped, bounded at ten thousand
points, and the row becomes the length the text produced. That length, not the
stacked line height, is what the cell contributes to the row. Measuring an
auto-height rotated cell at its column width instead would wrap it on the
stacking axis, and the stack would then be wider than the column. Past the
bound the stack does grow past the column, the way an over-wide horizontal cell
overflows its own.

A vertical section transposes the body band about its own centre before the
flow fills it and rotates the painted band back about that same centre. Margin
line numbers label body lines and rotate with the band. Headers, footers,
notes and page borders are placed after the rotation and stay upright, and so
are a rotated cell's change bar and anchored drawings, which take the cell's
own upright row band and draw one bar for the whole cell. A vertical section
fills one band, so its column tracks are dropped and
`vertical section text is laid out in one column track` is recorded. Composing
the two would transpose each track about its own centre while the page rotates
about one, which is a wrong picture rather than a missing one.

For a main-body section whose source direction is exactly `tbRl`, the physical
body band retains the written margins before transposition and section vertical
alignment. Selected ordinary header/footer flow does not replace that rotated
band with the horizontal furniture-cleared band. The same-angle `tbRlV` source,
other orientations and table-cell rotation retain their existing policies.

Main-body `tbRl` paragraphs with positive exact line spacing carry a private
baseline policy resolved through styles, numbering and direct properties.
Explicit baseline alignment uses 0.8 times the exact line height. Absent, auto
and center alignment add half the sum of actual face ascent and signed descent,
scaled to the actual run size. A graphics-only line or unavailable face metrics
retain the existing baseline rather than supplying an unqualified text offset.
Raw cached and transient line advances,
font metrics, font identity and authored baseline offsets remain unchanged.
The separate baseline is applied when painting each fresh or reflowed line,
including rich text, field substitutions and nested text groups. Body line
numbers use the same baseline and price top border padding once. Underline and
strike positions follow that same baseline. Highlight, link and fragment boxes
retain the actual line container band. Wrapping reservations price that same raw
line-height band before and after rebreaking, without accumulating a baseline
adjustment. Upright notes and furniture do not inherit this body policy. These
bounded rules do not qualify general mixed-font or other vertical contexts.

Right-to-left tables reverse visual column placement without changing logical
cell ownership. Both grammars satisfy that sentence. The DrawingML `a:tbl`
reverses inside the slide renderer. A WordprocessingML `w:bidiVisual` table
carries the fact on the lowered table block, and the row painter places the
logically last cell first. The lowered column widths, every cell's grid column,
the retained semantics and the structure tree stay in reading order, so cell
ownership, the body fragments and the accessibility contract are unchanged. A
left-to-right table takes the same placement arithmetic it always did.

A row's omitted leading grid columns move that row alone. The resolved offset
is `w:wBefore` when present and otherwise the width of the `w:gridBefore`
columns, measured on the row's own leading side, which is the trailing side of
the logical grid for a bidirectional table. The table origin, the table width
and every other row are unchanged, and the row's remaining cells occupy the
grid columns they actually cover. A resolved `w:tblCellSpacing` follows ECMA-376 section 17.4.45 half-distance
semantics: each cell edge carries one spacing width (`2 * w` between adjacent
cells), and outer table edges carry twice the spacing width (`2 * w` between
the table perimeter and outermost cells). A row-level value wins over the table's.

A `w:tblpPr` table is positioned rather than flowed. Its origin comes entirely
from the resolved anchor, so `w:tblInd` does not contribute, and the flow
cursor does not advance, so every block after it sits where it would have sat
without it. `w:horzAnchor` and `w:vertAnchor` lower onto the same anchor frames
a floating drawing uses, with `margin`, `page` and `text` reading as the margin
frame, the page frame, and the text column or the anchoring block.
`w:tblpXSpec` and `w:tblpYSpec` are alignments against that frame and win over
the offset, except that paragraph- and line-relative vertical alignments
(`vertAnchor="text"`, `ST_RelativeFromV::Paragraph`, `ST_RelativeFromV::Line`)
anchor at the paragraph or line top rather than offsetting by full page text
height. `tblpYSpec="inline"` is how the grammar spells not floating, and an
absent `w:tblpPr` means the same, so both leave the table in the flow.

A float pushes one square keep-out band onto the page, carrying
`w:leftFromText`, `w:rightFromText`, `w:topFromText` and `w:bottomFromText`.
Text flows around it through the same reflow the wrapping drawings use, and a
float anchored to a later block still pushes the text above it aside, except
that any look-ahead obstacle that cannot be cleared vertically obeys the
minimum wrap-sliver width guard atomically so full-width obstacles never shred
earlier lines into slivers. A float
measured from its own block has no vertical position until the flow places that
block, so the first pagination pass records where it landed and the second
offers that rect to the text above it. Those are the same two passes a
paragraph-relative drawing takes, and a document with no float still paginates
in one. The look-ahead offers a float at the place it settles on the page being
built, and only a float measured from its own block is re-offered across the
two passes, so a float that moves to the next page for any other reason leaves
the text above it holding a band it no longer needs.

A floating table whose opening unit (header prefix plus first body row, or its
single row) cannot fit or split on the current page moves whole to the next page.
Page-anchored floating tables (`vertAnchor="page"`) extend to `page_height` when
`compatibilityMode <= 14` (`!modern_compat`) and the page has no footer blocks,
and otherwise to `max(body_bottom, page_height - footer_distance)`. Legacy (`compatibilityMode < 15`) margin-anchored, text-anchored, or
omitted-`horzAnchor` non-`bidiVisual` floating tables with omitted `tblpX` and
`tblpXSpec` overhang by `-first.margin_left`. Splittable floating tables clamp
their wrap-settlement height to the page body height (extending down to the page
bottom when anchored above the top margin), split ordinary rows across
continuation pages using the same row-splitting and `keep_with_next` contract
as flowed tables, re-resolve horizontal position on continuation pages, and
repeat preceding header rows whenever the continuation row fits or splits
beneath them. A page-relative or margin-relative floating table normally stays
on its anchored page because its frame resolves to the same coordinates on
every page, except that an indivisible page-relative or margin-relative
floating table without explicit vertical alignment or prior floats on the page
pulls upward against `page_height` (clamped to the top margin) when its height
fits within `page_height - margin_top` but its explicit `w:tblpY` origin would
overflow `page_height`, and a full-width page-overflowing floating table whose
top overlaps earlier painted content moves to the next page and is omitted from
look-ahead wrapping of those preceding paragraphs. Consecutive nested tables
inside a table cell carrying cell-text-anchored `w:tblpPr`
(`vertAnchor="text"` and column/character or `horzAnchor="margin"` horizontal
anchor) share one vertical band side by side when their horizontal spans within
the cell do not overlap, while overlapping or page/margin vertically anchored
nested tables stack vertically.

`w:tblOverlap` is a rule between floating tables, resolved within one page. Two
floats that both allow the overlap are left intersecting, and otherwise the
later one in body order drops below the earlier one's keep-out band.
Facing-page and section-scoped resolution is not modelled.

Two limits are deliberate. A table that does not float still takes the full
measure beside a float rather than narrowing its columns inside the keep-out
band, because that is a re-layout rather than a re-position, and therefore drops
below any floating table or non-`none` wrapping drawing, shape, text box, or
body frame on the same page (including non-paragraph-relative lookahead wraps
that fit within the page band on single-page flowed tables) whose keep-out band
overlaps a flowed row (`WrapType::TopAndBottom` on vertical overlap alone, and
`Square`, `Tight`, or `Through` on both horizontal and vertical overlap, while
skipping full-page-height backdrop wraps, wraps starting at or below
`page_bottom` such as footer frames, and `w:framePr w:wrap="none"` furniture
frames, and never pushing an un-fittable row off an otherwise empty page or
fresh continuation page). A flowed ordinary
row breaks across pages at complete paragraph boundaries or at line boundaries
that preserve widow and orphan minima (two leading lines and two trailing lines
in modern compatibility modes 15 and above, and pulling a `3 + 1` split back to
`2 + 2`), while allowing a three-line cell paragraph to split `2 + 1` when two
lines fit in legacy compatibility modes below 15 (`legacy_table_positioning`),
and still honoring `w:keepLines` and intra-cell `w:keepNext` chains. Each cell
advances independently at a
safe boundary, and a continuation fragment retains the same logical row and
cell ownership. A page break repeats preceding header rows, records another
body-layout fragment, and extends vertical borders and fill without adding a
horizontal border at the artificial break. Whole-row barriers are `w:cantSplit`,
header rows, nested tables, clipped and exact-height rows, rotated and anchored
content, malformed implicit merges, and page-break-before. When a paragraph-only
`w:cantSplit` row is still taller than an entire fresh empty or continuation
page (having already moved off any non-empty page), pagination overrides
`w:cantSplit` and splits the row across continuation pages rather than clipping
overflowing lines off the bottom of the paper, whereas `w:cantSplit` rows
containing a nested table remain unsplit. Intra-cell `keepNext` chains stay together by backing
the split boundary before the chain (or moving the row whole when no earlier cell
paragraph fits), while `keepNext` on a cell's final paragraph does not block
intra-paragraph splitting. An unsplittable row taller than a
fresh page paints once with visible overflow rather than retrying indefinitely.
Rotated, anchored, nested-table and exact-height rows keep their
whole-row placement, including exact-height clipping, while non-`cantSplit`
`vMerge` rows split across page breaks with clamped and materialized merged
boxes.

### Row splitting and vertical alignment

A flowed ordinary row breaks across pages at the same complete paragraph and
line boundaries whether or not it carries `w:vAlign`. Vertical alignment
positions the cell content inside the space the row occupies. It does not make
the row unsplittable and does not change the lines each page carries.
`w:vAlign` is not a whole-row barrier. The barriers are `w:cantSplit`, header
rows, nested tables, clipped and exact-height rows, rotation, anchored
content, malformed implicit merges, and page-break-before, while non-`cantSplit`
`vMerge` rows split cleanly across page breaks (clamping and materializing
merged boxes with trailing split heights on both flowed and floating tables)
and intra-cell `keepNext` chains are kept intact without blocking earlier
splits in the same cell. The continuation fragment keeps the same logical row and
cell ownership. Across upright non-continuation cells in a row, top margins
unify to the row maximum (and bottom margins unify across upright
non-continuation non-`starts_vmerge` cells), and centered or bottom-aligned
cell content subtracts both top and bottom cell margins.

A conditional table-style region's `w:trPr` resolves base first, exactly like
its cell layers. The style's base row properties apply first, then every region
that scopes a whole row, which is the whole table, the two horizontal bands,
the first row and the last row, in the same ascending priority, then the row's
own direct properties. A column or corner region formats part of a row, so its
row properties cannot decide that row's height or grid offsets.

Word table styles resolve base-first through `basedOn`, then apply table-region
properties in deterministic whole-table, band, edge, and corner priority. The
priority order is whole table, the two vertical bands, the two horizontal
bands, the column edges, the row edges, then the four corners, and a later
region overrides an earlier one. The horizontal band therefore outranks the
vertical band. The `basedOn` chain flattens for one region before the next
region applies, so a base style's `firstRow` still beats a derived style's
`wholeTable`. Banding counts whole bands of the resolved
`w:tblStyleRowBandSize` and `w:tblStyleColBandSize`, defaulting to one, and
starts after the header row or first column when the table look designates one.
The header row and first column are in no band.
Table-style paragraph properties sit between document defaults and paragraph
styles, and table-style run properties sit at the same place in the run chain,
so a `firstRow` region's `w:rPr` reaches the header row's runs. A conditional
region's `w:trPr` is modeled and round-tripped but not applied, which is row
geometry owned by F-268a. Region selection reads the table look together with
every `w:cnfStyle` on the row, the cell and the cell's paragraphs. Direct table
and cell properties remain the final overlay. An explicit
cell `nil` border suppresses the corresponding edge, including an outer edge.
A cell `none` border behaves as an unset cell edge and inherits the corresponding
table border. Painting and row border bands share this resolution.
The model retains `nil` and `none` as distinct source tokens because an
unrelated table or document edit must not normalize producer XML.

An empty resolved Word cell fill paints no background, like automatic
fill. Resolve the direct and inherited shading slots before testing
the fill. A direct empty fill therefore suppresses inherited shading
and supplies no cell background to the automatic text color resolver.
Save and reopen preserve the empty source value.

When a positive-width table cell has horizontal margins that meet or exceed
the column width, layout retains a tiny positive text measure (`0.01` pt) so
character-level overlong word wrapping still runs.

### Table border precedence

A table style's `w:tblBorders` are table borders, not cell borders. They resolve
into the table's base border set under the table's own direct `w:tblBorders`,
and their outer edges apply to the table's outer edges only (ECMA-376 Part 1,
17.4.39). A cell edge uses its direct `w:tcBorders` value first, then the table
border set. A direct table border therefore replaces the style grid for that
edge, so an all-`none` direct table border paints zero edges instead of
inheriting the style's single grid. A direct `none` on the inside edges removes
those bands while the outer edges keep their own values. Row-level `w:tblPrEx`
exceptions overlay the resolved table properties for that row before cell
overrides apply: `w:tblBorders` replaces the table border set for that row (so
row-level `none` edges suppress inherited table borders while direct
`w:tcBorders` still wins), `w:shd` sits between direct `w:tcPr/w:shd` and
table-style shading, `w:tblCellMar` overlays table default cell margins edge by
edge, `w:tblCellSpacing` and `w:jc` sit between `w:trPr` and `w:tblPr`,
`w:tblInd` shifts an exception row's horizontal offset when alignment does not
override it, and `w:tblLook` overlays conditional region flags for that row.
Painting and row border bands share this resolution.

A table without an explicit style uses the authored default table style.
Its modeled base width, alignment, indent, borders, shading, look, and cell
margins resolve base-first before direct table and cell overlays. Direct
`w:jc` left, center, right, start and end values override style alignment.
Center uses half the free width, and right or end uses the full free width.
Other values retain the resolved left indent. Direct width behavior remains
unchanged. Absent side margins resolve to zero after the selected style chain.
Intrinsic autofit width and final layout apply direct cell margins edge by
edge, including explicit zero, before falling back to the table margin.

For the qualified built-in default with ID `TableNormal`, name `Normal Table`,
table type, default flag, gallery priority99, semi-hidden and unhide metadata,
zero dxa indent and zero top and bottom margins, the effective base LEFT margin
is108 twips. Authored side values0,108 and288 in the pinned native controls
share that left text start. Custom default identities preserve their authored
margins. This bounded exception applies at the base style layer, so derived,
direct table and direct cell overrides still win. It preserves every other
property and does not assert a right-padding or wrapping exception.

Compatibility modes below15, including an absent mode, compensate eligible
top-level LTR, nonfloating tables. Left and start subtract the first accepted
cell's resolved left margin when a resolved dxa indent exists. Right and end
add that same left margin to the full free width even when indent is absent. Center,
modern, nested, bidi and floating placement retain their existing policies.
An absent indent differs from an explicit or style-inherited zero. This uses
`LayoutInput::legacy_table_positioning`, including retained engine cache
qualification, independently of tab and footnote compatibility facts. The
required public field is an intentional pre-1.0 struct-literal source break.
Relative bundled-font geometry is tested without claiming Word's subpoint
border quantization or absolute Arial and Caladea parity.
The direct table facade can author auto, fixed, and percentage width modes,
left indentation, fixed or autofit layout, shading, aggregate or individual
borders, default cell margins, conditional look flags, and the complete active
grid. Grid replacement synchronizes the fixed table and covering-cell widths,
including cells that span multiple columns and rows with leading or trailing
grid omissions. Invalid coverage and overflow do not reach layout because the
mutation is rejected before publication. Explicit `none` borders remain
modeled inputs, so layout can distinguish suppression from an omitted edge.
Rows can directly author minimum or exact height, repeat and split policy,
alignment, grid omissions, and conditional regions. Cells can directly author
horizontal and vertical merge topology, width, borders, margins, fill,
vertical alignment, six Word text directions, wrapping, conditional regions,
and nested tables. Layout receives only candidates whose rows cover the active
grid exactly and whose vertical continuations match the immediately preceding
row at the same grid range. An explicit false toggle remains a direct layout
input rather than becoming absence.
Cloned rows enter layout as ordinary reopened rows. Their minimum or exact
height, repeat and split policy, grid omissions, nested tables, and merge ranges
use the same validated inputs as an authored row. Removing a merge restart
promotes the matching continuation below before layout, so pagination never
receives an orphan continuation from a successful row removal.
Paragraphs without an explicit style use the authored default paragraph style.
When a run names a paragraph style with a reciprocal character-style link, the
linked character inheritance chain supplies its run properties. All three
paths consume the validated style graph before direct formatting overlays.

Anchors whose horizontal frame is `column` or `character` resolve within the
cell content box. Page and margin frames remain page-relative. Paragraph and
line vertical frames use the cell paragraph position. Foreground anchors paint
with cell content, while `behindDoc` anchors enter the page-behind layer.

Word table lowering also assigns logical ownership before pagination. A table
owns rows in source order. Repeating header rows use `TH`, ordinary cells use
`TD`, and each cell owns its source-ordered paragraph and nested-table nodes. A
header repeated on another page creates another marked-content occurrence for
the same logical cell.

### Caller-width Word block measurement

The deterministic Word engine can measure one modeled paragraph or table at a
positive caller width without constructing pages. It loads the same embedded
and bundled fonts, revision projection, styles, numbering, images, paragraph
line breaker, table grid, cell margins, borders, spans, nested-table recursion,
and ordered diagnostics as whole-document layout. Related header and footer
blocks use the same relationship-scoped media registry. Paragraph height
includes before and after spacing. Table height is the sum of resolved row
heights.

Measurement returns fractional point height. A caller that writes the result
to a Word twip field rounds upward before constructing `Length::twips`, so the
minimum does not become smaller through `Length::pt` truncation. Measurement
uses a fresh deterministic engine and does not publish pagination state or
touch facade layout caches.

### Autofit

Word and PowerPoint autofit are separate algorithms. The Word table-layout
counterpart comes first.

A Word table takes content-driven column widths only when the effective
`w:tblLayout` is autofit or absent **and** the effective `w:tblW` type is
`auto` or absent. That is narrower than the literal ECMA default, which applies
autofit whenever `w:tblLayout` is absent. The narrowing is deliberate. An authored `dxa` width keeps the declared grid, while an authored `pct` width
scales the declared grid proportionally to the requested share of the available
width (preserving ratios above 100% when `w > 5000`), and a non-fixed `auto` width without explicit `dxa` cell widths clamps
an overflowing grid proportionally to the available width. When
`w:tblGrid` is absent, empty, or all-zero, column widths are inferred across
rows from explicit `dxa` or `pct` `w:tcW` widths (filling any unspecified
columns from remaining target width, and handling `w:gridSpan`) before falling
back to equal column widths. When `w:tblGrid` has a mix of positive and zero
columns, or when a row's physical column count (`w:gridBefore` plus cells plus
`w:gridAfter`) exceeds `w:tblGrid`, or when a row's logical `w:gridSpan` sum
exceeds `w:tblGrid` with explicit overflow `w:tcW` widths or tracked cell
revisions, the declared positive columns seed row-based
inference for the zero or overflow slots before any table-level scaling runs
once. In tracked view, when retained deleted cells make a projected row's
logical column count exceed the active `w:tblGrid` and a historical
`w:tblGridChange` grid covers those columns, the historical grid supplies the
base column widths before scaling. The effective width is
the authored one, direct or inherited, read before the ordinary path drops a
direct non-percentage width in favour of the declared grid.

`w:tblPrEx` row-level exceptions also carry tracked `w:tblPrExChange` revision
markers, which emit a left-margin change bar on the affected row in tracked
view. When a table carries explicit `w:tblW w:type="auto"` with absent
`w:tblLayout` and no explicit `dxa` `w:tcW` cell widths, autofit sizes columns
to content rather than locking onto a dummy `w:tblGrid`, while explicit-`dxa`
cell-width tables and omitted-`w:tblW` tables preserve declared grid widths.
In tracked view, percentage column-width inference (`w:tblW w:type="pct"`)
retries strictly over live rows when deleted rows carry conflicting historical
cell percentages, empty active `w:tblGrid` elements retain `w:tblGridChange`
fallback widths, and autofit aligns historical grid fallback columns via
tracked active/historical merging. When adjacent inline tables merge, an
all-deleted opening table keeps the header prefix open so a following
replacement table retains its repeating `w:tblHeader` rows without summing
preceding deleted rows into pre-table header height. Wrapping anchors inside
header and footer table cells register as furniture wrap obstacles alongside
flow-paragraph anchors, and cell `ST_RelativeFromV::Paragraph` anchors resolve
from pre-`space_before` paragraph origin while `ST_RelativeFromV::Line` anchors
use post-`space_before` line origin.

When it engages, each cell is measured twice through the production cell
content path, once at a wide trial width for its maximum content width and once
at a one-point trial width with character-level overlong word splitting disabled
for the minimum, which is its longest unbreakable run. Intrinsic horizontal
padding includes direct cell margins, row-level `w:tblPrEx` margins, and
resolved row or table cell spacing so it matches the production pass. Measurement consumes a clone of the numbering state and discards its
diagnostics, because the production pass that follows emits both for real. A
cell's own `w:tcW` sets its preferred maximum width (whether narrower or wider
than unwrapped content), never below its measured minimum. Single-column cells
populate the column minima and maxima first (followed by historical grid column
seeding for empty tracked deleted columns), and spanning cells (`w:gridSpan > 1`)
are then processed in ascending span length, distributing only the positive
deficit above the current spanned sum equally across their covered columns while
keeping each column's maximum at least its minimum. A cell that
holds a nested table contributes that table's declared grid instead of a
measured width, because measuring it at two trial widths would make it autofit
twice as well and a table nested `n` deep would cost three to the `n`. The
production pass that follows still lays the nested table out for real. If every
maximum fits, the columns stop at their content. If every minimum already
exceeds the caller's width, the minima scale down to it. Otherwise each column
takes its minimum plus its proportional share of the remaining slack. A table
with nothing measurable keeps its declared grid.

**PowerPoint stores its own computed answer in the file.** Trust it.

- `a:noAutofit`, the default: draw and overflow. **Do not clip.** Spilling looks
  less broken than truncation.
- `a:spAutoFit`: the stored `a:ext` is what PowerPoint last computed. Do not
  resize.
- `a:normAutofit fontScale="62500" lnSpcReduction="20000"`: apply verbatim. This
  is both cheapest and most faithful, because it reproduces exactly what the
  authoring application decided. Font scale applies to every effective run and
  bullet size. Line-spacing reduction comes off the percentage, so 150 percent
  less `lnSpcReduction="20000"` is 130 percent, and omitted spacing counts as
  100 percent. Exact point spacing is unchanged.
- Only a bare `<a:normAutofit/>` needs iteration, and then walk PowerPoint's own
  quantised 2.5 percent ladder rather than binary-searching a continuous scale,
  so the computed value matches what PowerPoint would have written. The ladder
  runs from 100 percent through a 25 percent floor, at most 31 candidates and
  typically one to three. A per-layout shaping cache makes repeat passes nearly
  free. If the 25 percent candidate still does not fit, draw it visibly without
  clipping.

### Slide text layout as data

The lines a slide draws are also available as data, so a caller can check a
deck for overflowing text without rasterising it. `rpptx_render::layout_shape_text`
takes the path shape lowering takes, the content box, its quarter turn for
vertical text, paragraph stacking, autofit and anchoring, and returns a
`ShapeTextLayout` instead of positioned elements. Lowering calls the same
helper with a width factor of one, so the reported lines cannot drift from the
PNG and PDF output.

Values are points. Rectangles use slide coordinates for the shape's unrotated
frame, the box `a:xfrm` describes before rotation and flips, moved with the
shape's centre through its parent groups. `frame` is that box and `usable` is
its text rectangle minus insets, where lines wrap. Vertical text is reported in
its reading frame, the usable box turned a quarter turn about its centre, so its
`height` compares with `usable.height` exactly as horizontal text does.

Each `TextLineLayout` gives its zero-based paragraph, its run and field text as
drawn without the bullet marker, its bounds, its baseline, and the largest run
point size on the line after autofit scaling. The bounds span every drawn item,
bullet included, and the full line height. Rich spans appear in logical order,
as extraction reads them. Line text keeps the spaces the renderer draws, so a
line can begin or end with one.

`overflow` applies the test the bare normal-autofit ladder uses to accept a
candidate. Every line must fit its available width and the whole stack,
paragraph spacing included, must fit the usable height, each within 0.01 point.
What that means follows from what each mode draws.

- `a:noAutofit`: the text at its own size. A frame one line too long
  overflows.
- `a:normAutofit` with stored values: the text at the stored scale, which
  `font_scale` reports. Overflow means the stored scale no longer fits, for
  example after an edit.
- A bare `a:normAutofit`: the first ladder candidate that fits, reported in
  `font_scale`. It overflows only when the 25 percent floor still does not fit.
- `a:spAutoFit`: the stored extent, which the renderer does not grow. Overflow
  means the stored extent is smaller than the text under the bundled fonts, so
  a renderer that does not resize would spill it.

A width factor multiplies the usable width before line breaking and keeps its
left edge. Autofit runs against the narrower box, so `0.95` answers whether the
frame still fits when another renderer takes five percent of its width.

`Presentation::text_layout_deterministic` resolves the same staged package and
deterministic fonts as `to_pdf_deterministic`. It reports each text-bearing
shape of each slide's own shape tree with its slide index, shape id, name, and
effective autofit mode. Layout and master shapes, SmartArt, table cells, and
text bodies that draw no visible character are left out, since an empty
paragraph taller than a thin divider would otherwise read as overflow.

### Explicit stored text fitting

Ordinary rendering and saving trust existing fractional stored normal-autofit
values and do not publish new scales or bounds. Explicit authoring uses the
same resolved text, selected caller font faces and line stacking, with a
separate physical containment predicate. Each emitted line uses its actual
baseline, selected-face descent and shifted spans. Bullets, empty-line end
properties and enabled edge paragraph spacing contribute to the extent.
Every line must fit its available width and the physical stack must fit the
usable reading-frame height within 0.01 point.

Authoring measures physical extent in a zero-origin reading frame while
returning the original usable bounds. Changing an owner width must not change
height merely through cancellation of absolute transformed coordinates.
Allocated source shape height and painted baseline or glyph extent are
separate quantities. Explicit authoring preserves the ordinary renderer's
baseline policy and measures the last participating baseline plus the
selected face descent, baseline shifts and source insets. Native allocation
alone does not replace the physical containment predicate. A native allocated
extent difference is classified separately only when original-source owner
geometry, fonts, anchors and transforms establish the physical extent and
independent PDF and native PNG comparisons establish painted containment.
This distinction does not relax stored scale, reduction, refusal or owner
preservation requirements.

Normal refresh tests the approved fourteen scale/reduction pairs in order.
For each pair it reshapes both Q, positive half-up whole-point run sizes, and
S, original nominal sizes with the persisted fractional pair. Both trials
must fit. An unfit final pair is an atomic error, not a successful floor.
Uniform fit tests every integer point size from the caller maximum down to
one. It retains run families unless a family is explicitly supplied, writes
the chosen size to run, paragraph-default and end properties, enables wrapping
and removes autofit. Empty frames are accounted for without fabricated lines.

Refresh inventories physical slide, layout, master and notes text owners,
including nested shapes and table cells. Shared owners must satisfy every
instantiated context. Unused shared owners, unsupported opaque text owners,
ambiguous IDs and unsupported transforms refuse before publication. A shape
resize preserves its source top, centre or bottom anchor through its own
rotation and flips and the checked parent affine scale. Vertical reading
resizes the corresponding local dimension. Distributed and justified anchors
have no single preserved anchor and refuse. Table-cell Normal refresh and
uniform fit use the existing cell box. Shape-to-fit cells refuse atomically.

Authoring preflight resolves source namespaces for body properties and autofit
choices. Explicit foreign or rebound lookalikes refuse refresh and uniform fit
before typed flag inventory. Ordinary import, unchanged save and rendering
remain available. Known choices retain opaque lexical attributes and inherited
wrapper scope through owned changes. A no-op planned result leaves its source
part untouched.

All changes are planned on a staged package before any owner is written.
Successful publication invalidates native completed-layout caches once.
Formatting and extent changes preserve existing logical Python handles.
Reports carry the operation's owned font contribution diagnostics and separate
accepted Q/S trial facts from the actual current persisted trial. A report is
read-only and never refreshes an owner implicitly.

The explicit legacy Word shaping provider preserves old per-segment Unicode
shaping chunks without adding script-only buffers. Actual bidi-level changes and
explicit-direction resolution remain barriers. Shaping cuts remain selected even
when wrapping is disabled, while no-wrap spans publish no soft break. Empty
occurrences retain their source context without a break. Generic and nonlegacy
rich/PowerPoint shaping retain their existing script, language, fallback and caps
policies. This bounded provider correction does not complete main Word policy
wiring, positioned field companions, R4 composition or native qualification.

## Performance

PresentationML parsing and supported authoring use
`rpptx_oxml::MAX_PRESENTATION_NESTING`, currently32. Group lineage, flattening,
timeline group geometry and renderer group lowering use explicit stacks in
source order. Layout admission validates slide, layout and master trees, and
render admission validates caller-created resolved group graphs before copying
them. Named errors past the bound preserve the existing transform order,
clip correspondence and staged authoring atomicity. Unchecked constructors
do not guarantee arbitrary malformed graphs are safe.


`Document` keeps a bundled-omission cache and a system-opt-in cache. `layout`,
`layout_with_options`, `render_page_to_png`, `render_page_to_svg`,
`render_pages`, `render_all_pages`, `to_pdf`, `save_pdf`, and `layout_page`
share the bundled cache when `RenderOptions.use_system_fonts` is false. False is
derived `Default`. `layout_page` and `layout_page_with_options` keep their route
through `layout_with_options`. The same methods share the normal cache when the
field is true. Their diagnostic twins use that same choice for an empty caller
font slice and return the cached `Arc`. `Arc::clone` preserves sharing. A
nonempty caller list is caller, then embedded, then the selected tier, and it is
wrapped with `Arc::new` only when the private helper calls an owned method. That
`Arc` is not the omission cache. Deterministic methods ignore the field and keep
the bundled cache. `layout_with_fonts` stays caller-only.
`layout_with_fonts_and_bundled_fallback` and both alias methods stay caller plus
bundled. `layout_with_additional_fonts_and_options` stays caller plus the normal
engine and ignores the field.

Without selected caller fonts, Python `Document.layout()` and
`Document.layout_page()` read the bundled snapshot when `system_fonts` is false.
`system_fonts` true reads the normal snapshot, and a build without
`system-fonts` returns the documented error. Empty sequences and valid empty
directories are omission. Nonempty caller fonts keep caller priority and use the
public route table for that same tier. They do not call the private helper and
they do not call the normal font methods when the tier is bundled. `page_count`,
`to_pdf`, `to_pdf_with_diagnostics`, and every render helper, including
`render_all_pages` and its diagnostic twin, use that same keyword and the same
public route.

PowerPoint slide raster export also stays on the facade-owned deterministic
path. `Presentation::slide_png_deterministic` renders one zero-based slide and
returns `None` outside the presentation. `slide_pngs_deterministic` renders all
slides in producer order. Both resolve the same staged package and layout as
`to_pdf_deterministic`, enforce the existing finite 600 DPI ceiling and 256 MiB
decoded-output ceiling, and call the shared PNG backend without introducing a
binding-private render path. Python PDF, slide PNG, notes PDF, and notes PNG
methods release the GIL around these native operations.

Bundled Georgia fallback selects the original Gelasio upright or italic
variable face at the requested selected weight. Segoe UI fallback selects
Selawik Regular or Bold. Selawik has no genuine italic face, so missing styles
use the provider's explicit synthesis policy. Authentic caller and embedded
faces retain precedence. Unrelated family and CJK selection remain unchanged.
These are approximate substitutes with bounded measured guarantees, not
universal outline, wrapping or line-pitch equivalence.

For pinned Georgia references, Gelasio matches the95 isolated printable ASCII
advances in regular, bold and italic. Bold-italic differs on j by1/2048em.
The21 measured string controls differ on two ligature-rich strings in each
style, even with kerning disabled. Selected line extents differ by
0.13330078125em. At12pt and180pt width, an independent greedy regular control
wraps to35 versus36 lines. That algorithm is not native Word or product
pagination authority. Pinned Selawik Regular and Segoe UI Regular5.31 match
95 isolated ASCII and21 kern-disabled string advances. Kerning-enabled
controls differ on19/21 strings, with a measured maximum0.39111328125em.
Selected Word line totals agree, while generic HarfBuzz line extents differ.
No measured Segoe UI Bold parity is established.

Aptos and Aptos Display remain approximate fallbacks when the actual selected
physical face is not the requested family. Caller aliases select faces but
cannot authenticate their physical family. Successful nonempty final
contributions produce an ordered, deduplicated diagnostic naming the request
and actual selected face. Provisional probes and rejected scopes do not
contribute warnings. Cache replay preserves committed request identity.
Diagnostics are operation-owned facts copied into returned layouts, not a
persistent last-render registry. They do not independently change paint bytes.

Explicit Word symbol runs and qualified numbering bullets use a bounded
original-family mapping when no authentic original face covers the stored
code. SymbolB7 maps to U2022. WingdingsA7, D8, FC,76,71,6E and FE map to U25AA,
U27A2, U2713, U2756, U2751, U25A0 and U2611 respectively. Low-byte and F000
forms share the qualified interpretation. The existing PPT F0B7 bullet route
remains compatible. Caller labels alone cannot claim original symbol identity.
Unknown codes, Wingdings2/3, unrelated private-use text and ordinary text are
not globally rewritten. Source XML and stored codes remain unchanged.
Monochrome Unicode substitutes preserve the measured semantic symbol, not
original Wingdings outlines, dimensions or advances. U2610 checkbox coverage
is separate from the WingdingsA7 section-square mapping.

### Cache candidate order, offsets and restart authority

The shaping memo keeps its newest-first exact-key choice and the Word
paragraph cache its oldest-first choice. Their sorted fingerprint indexes visit
only same-fingerprint candidates, in those orders, and each candidate still
runs complete model equality before any width, revision, grid or script
context check. A collision grants only a candidate.
An indexed lookup first visits the newest 24 shaping entries or the oldest 26
paragraph entries in the old order, then only same-fingerprint candidates
beyond that window, so every equality and context check runs on the same
entries in the same order as the old scan, and output is unchanged.

The monotone line splitter carries checked scalar offsets through its plain and
multilingual seams instead of recounting prefixes. Arbitrary hyphenation ranges
keep their independent derivation, and checked uncertainty falls back to it.
The multilingual break pass skips only the ICU segmenter when no character has
the ComplexContext line-break class. UAX14 opportunities and the final
multilingual filter always run, keeping ASCII alphanumeric characters joined
by `/` (such as `SM2/SM3/SM4`) unbroken while non-alphanumeric flanking
characters retain their normal break opportunities.

The ICU word segmenter runs in its LSTM-only mode. The pass keeps an ICU
boundary only when the characters on both sides have the ComplexContext class,
so the Chinese and Japanese dictionary of the automatic mode never decides an
opportunity. Raw LSTM and automatic vectors differ for Chinese and Japanese
text, while the effective opportunities are pinned equal on same-byte Thai,
Lao, Khmer, Myanmar, Chinese, Japanese, Korean, Latin, mixed, adjacent-script,
punctuation, combining, surrogate and protected-split samples. A later
mismatch returns the pass to the automatic mode.

Built-in faces are inflated from their compressed assets on first byte request.
Their decoded bytes, face order, family, style, weight, stretch, monospace flag
and face index equal the original TTF files and their actual fontdb parse, so
font identity, selection and shaping are unchanged.

A restart body entry matches only after its fingerprint. A not yet computed
memo slot may then accept a sealed row whose temporary upgrade is the same
allocation as the current input owner. Every equal-new, dead, different,
nonplain, failed or already computed case runs the old identity writer, so
exact serialized bytes remain authoritative. Output is unchanged.

### Word-only Wingdings 2 mapping

Qualified numbering bullets and explicit `w:sym` runs in `Wingdings 2` map both
the low byte `0xA1` and `U+F0A1` to the black square `U+25A0`. The mapping is
bounded to Word's symbol methods and does not rewrite ordinary private-use
text. An unmapped `Wingdings 2` code such as `U+F0A7`
keeps its stored code and reports one diagnostic, `Unknown Wingdings 2 symbol
U+F0A7: original code retained`. The Wingdings, Symbol, and PowerPoint control
mappings above stay unchanged. Source XML and stored codes remain unchanged.

Normal `FontManager` construction clones one process-lifetime snapshot of the
bundled and system face table. Installing, removing, or replacing a system font
therefore takes effect after process restart. File-backed faces share an
`Arc<[u8]>` by canonical file identity, including distinct TTC collection
indices, through a 256-entry and 128 MiB process cache. Poisoned process locks
recover by rebuilding the requested entry. Deterministic managers build from
bundled fonts only. Caller-font managers build from caller bytes only.

The release performance regression source-builds exactly 1,000 one-page
paragraphs and lays them out with bundled fonts only. Its inactive test-binary
allocator tags allocations by measurement generation, which keeps fixture and
prior-stage deallocations outside the active count. Deterministic layout must
stay at or below a 64 MiB peak and at or above 250 pages per second. Direct PDF
rendering from that returned layout must stay at or below a 16 MiB additional
peak and at or above 1,000 pages per second. Layout and PDF timings are separate.
The gate runs in release mode as one exact ignored test with one test thread on
the pinned Ubuntu 24.04 CI runner.

The Word fidelity harness exercises the production deterministic PNG boundary
through `rdocx-cli render` at 150 dpi. It compares the union of Rust and oracle
page indices for each document. Unequal dimensions are composited at the top
left of a shared white canvas sized to the larger width and height. A page
present on only one side is compared with a blank white counterpart of the
same canvas size. Page-count and dimension differences therefore remain visible
as scored rendering outcomes without changing pagination or raster production.
Before the external Writer render, the harness uses the existing
`Document::accept_all` API to create an untracked accepted copy. It reopens that
copy and rejects remaining modeled revisions, then gives only the accepted copy
to the isolated LibreOffice profile. The pinned source corpus is never changed.

Each reusable font manager keeps exact shaping results keyed by `FontId`, owned
source text, and floating-point size bits. The memo is capped at 2,048 entries
and 16 MiB. Exact hits search newest to oldest but do not refresh FIFO eviction
order. Each charged entry carries a 64-bit fingerprint that filters the scan,
but complete font, size, and text equality remains authoritative after a
fingerprint match. Shared line breaking shapes each parent text segment once
to derive its character spacing, then reshapes each exact UAX byte slice with
that spacing. This preserves exact glyph ownership and Unicode-scalar
provenance without repeating whole-parent shaping for every break opportunity. Resolution,
coverage misses, coverage fallbacks, and per-paragraph font traces also have
explicit bounds. Loading a different additional font set rebuilds face
identity and clears all dependent memo state.

One bounded ordered trace carries legacy resolution events and successful
nonempty final text contributions. A contribution retains the original
requested family and exact selected instance. Word paragraph, table and story
caches and PowerPoint text reuse replay this owned context, not a historical
font-ID-to-request map. Constructor-owned faces retain their existing tie
priority. Within the additional tier, later equal-ranked faces win after CSS
style, weight and stretch ranking. Ordinary legacy trace APIs retain their
selected-ID projection. Nested capture and replay validate owner, generation and selected
instances before publication. Probe-only and empty shaping do not contribute.
Owned string capacity is charged to cache budgets and overflow bypasses
admission. Rich Word paths which cannot satisfy cache safety remain uncached.


Caller font labels that differ from their embedded family names create
label-derived aliases to the exact loaded faces. Native callers can also set
explicit byte-free aliases from document-facing family names to loaded caller
families. Within the caller tier, resolution checks an exact sfnt family first, then an explicit
alias, then a label-derived alias, followed by the existing mapped alternatives
and generic fallbacks. Each generic fallback name likewise consults combined
caller-tier exact families and label-derived aliases under CSS weight and style
ranking before querying bundled faces. Candidate stretch, style, and directional weight choice
uses the same CSS-like `fontdb` query as ordinary family resolution. Explicit
aliases retain their ordered identity and lookup map as one deterministic
prefix capped at 256 mappings and 64 KiB of mapping plus lookup identity. An
equal update changes nothing. A changed update clears resolution and coverage
state while retaining loaded faces and shaping entries whose `FontId` remains
valid.

The Word engine caches only ordinary context-independent body paragraphs and
tables whose complete recursive payload is cache-safe. It also caches safe
header and footer variants. Paragraph keys compare the complete typed
paragraph, content width, and revision view. A stable borrowed `u64` paragraph
fingerprint prefilters lookup candidates. The complete typed equality remains
authoritative after a fingerprint match, so collisions cannot serve the wrong
block. Hits neither clone the owned key nor refresh its queue position. Table
keys compare the complete typed table projection, content width, revision
view, and whether result-local provenance is present. Header and footer keys
compare the story kind, variant, complete section properties and geometry,
relationship identity, complete typed part, canonical resolved part bytes, and
whether result-local provenance is present. The retained-work context
separately compares styles, numbering, section properties, headers, footers,
media, charts, chart theme and colour map, core properties, hyperlinks, notes,
theme, additional fonts, page background, and the document-wide
wrapping-drawing state. Numbering, drawings including `AlternateContent`,
fields, hyperlinks, relationships, media, generated markers, content controls,
preserved producer XML, and other traversal-sensitive input
bypass body reuse. Encountering any such body block disables later
retained-block reads for that layout, so inserting earlier numbering input
cannot leave a later generated marker stale.

Word numbering input carries the complete typed level and instance package
model, including start and replacement-level overrides. Decimal, alphabetic,
Roman, bullet, and `none` markers retain their established layout behavior.
Other standard formats cross the package boundary without being collapsed to
decimal. Until their visible formatter is implemented, layout and text exports
emit no invented marker. One deterministic counter owner keys values by
abstract definition and level. Plain concrete instances of one definition
continue its shared count. Distinct definitions remain independent, without
coalescing matching nsid values. Concrete `numId` remains the source and display
identity. Explicit startOverride consumption is tracked by concrete instance
and level, separately from shared counts. First ordinary use applies it once.
Replacement-level start and restart do not replace the definition's counter
policy. An ancestor resets deeper shared counts according to the base restart
owner, and rearms an override only for that ancestor's own concrete instance.
A zero lvlRestart preserves the deeper count.

An opted-in section event defers reinitialization until the definition's next
numbered item. That item initializes the root from its base start, even when
it is at a child level, and applies only the configured deeper resets. It
preserves consumed override state and does not consume a previously unused
override on this first section item. Subsequent items resume ordinary rules.
Body paragraphs and accepted table cells share document-order traversal.
`numId` zero suppresses only its paragraph and does not advance or corrupt a
later sequence. Header and footer stories use independent counter state.

Each resolved marker carries its displayed level, complete displayed context,
numeric forms with literal level text removed, source-derived punctuation
between levels, and concrete instance identity. Numbered TOC sources and REF
fields consume that result-local projection. They do not replay numbering or
maintain a second counter implementation. EPUB consumes the same selected
counter context, including effective table styles and nested accepted owners.
Its existing table writer retains visible flattening diagnostics. The ODT
writer reports a selected shared-definition continuation loss when concrete
list output cannot express it, without claiming unrestricted Word numbering
parity in that format.

Relationship-resolved embedded font faces enter `LayoutInput.embedded_fonts` under the
font-table record name. A plain sfnt content type is copied as stored, including
under a null font key. Every other accepted face is deobfuscated with its OOXML
font key before shaping. An unsupported content type names the part and supplies
no face bytes. This explicit document input has priority over bundled fallback
and needs no system-font discovery. Authored major and minor theme typefaces
therefore resolve to the embedded face in deterministic layout. Theme or font
mutation invalidates completed normal and deterministic layouts while reusable
engines compare the changed theme and font bytes in their full context.

A normal note keeps its package ID as its layout lookup key. The visible
footnote and endnote labels are assigned independently from the first body
reference to each note in projected document order. The same label shapes the
body superscript and an actual authored note-body marker. Qualified raw
footnoteRef and endnoteRef events render at their source run boundary using
resolved run styles. Imported marker absence remains absence. Literal custom
marks remain ordinary source text and render once. New native footnote and
endnote constructors publish explicit matching styled markers, including the
legacy add_footnote constructor. Older imported packages are interpreted from
their actual source, without guessing their creating API. Reordering the note part does
not renumber either marker. A removed note leaves the remaining IDs stable
while the displayed sequence closes the gap. The effective document and
section policy selects decimal, Roman, or alphabetic labels, a one-based start,
and continuous, section, or physical-page restart. When `numFmt` is omitted,
footnotes default to decimal numbering (`1, 2, ...`) and endnotes default to
lowercase Roman numbering (`i, ii, ...`). A custom mark uses its
authored text at both positions and does not advance numeric numbering.
Unstyled note-body `footnoteRef` and `endnoteRef` events render at the resolved
note paragraph font size rather than forcing superscript scaling when no
`vertAlign` is present.

New normal endnotes join the independent endnote label stream. Endnotes placed
at the section end follow that section's final body content. Document-end
endnotes begin in the measured free band of the final body page and carry to a
later page if needed. Footnotes reserve space on each reference page, either
at the page bottom or beneath the body under the effective policy. Authored
separator content replaces the synthetic rule. Short footnote and endnote
separator rules use Word's fixed 144 pt (2 in) width clamped to the section
content width, while continuation separators span the full content width.
Authored separator rules sit relative to the separator paragraph baseline
(`-0.24` times font size), using Word's line metrics (`ascent + line_gap` and
`descent`) for non-exact separator paragraph spacing. Footnotes reserve the
6 pt separator clearance above an authored separator beneath body paragraphs
while flowed table rows may sit flush against the top of a bottom-aligned
authored separator. Both bottom-aligned and `beneathText` footnotes include
the first placed note's `space_before` (when starting at line 0) below the
separator and reserve the final completed footnote's `space_after` when no
footnote continues to the next page (applied above the bottom margin for
bottom-aligned placement), matching reservation and placement. `beneathText`
footnotes add the matching 6 pt offset above an authored separator. Authored
endnote separators sit directly after `body_bottom` (including the final body
paragraph's `space_after`) on `reuse_last` pages and at `margin_top` on
dedicated or continuation endnote pages, followed by the opening endnote's
`space_before`, while synthetic hairline endnote separators retain the 6 pt
clearance offset.
Separator-only raw mark events are visible content, including their resolved
paragraph metrics. A present
empty authored record stays distinct from an absent record. Notes use full
section width with resolved paragraph indents and tabs for both measurement
and paint. Private current-note context is restored after success or error,
without turning a note-body marker into a body reference.

Prediction and committed note splitting consume one ordered source line-range
plan. A short fresh note that fits a fresh effective page retains whole-note
movement. An intrinsically long note may start beside its placed reference
with a nonempty first fragment. Carried notes precede fresh notes, with selected
separator and continuation-notice costs included once. A single line exceeding
the usable note area after notice costs overflows once on a note-only page rather than losing
source or repeating without progress. A carried note uses its
continuation separator at the next page and its continuation notice at the
page from which content continues. The pinned Word for Mac 16.113.2 build
shows both document-end notes on the final body page, section-end notes after
each section, and matching custom marks in body and note areas. It ignores a
`beneathText` placement request even with an explicit section property, while
the native renderer applies that OOXML policy.

A direct footnote or endnote reference in an otherwise safe body paragraph
remains cacheable. Its explicit
note ID is part of the complete typed paragraph key. Retained paragraph reads
compare the base context separately from the exact footnote and endnote parts.
Changing the reference misses that paragraph. Changing either note part keeps
ordinary paragraph reads enabled but rejects and then evicts retained entries
whose projected paragraph carries a note reference. Unaffected entries survive
successful publication into later transactions. Restart, table, header,
footer, and note-page reuse keep the exact full-context gate. Note references
inside tables, headers, or footers remain uncacheable because those retained
payloads do not own body note placement.
Cacheable paragraph and table entries share one immutable `Arc` block with the
active layout transaction. A private concrete side overlay holds result-local
provenance and the paragraph structure ids consumed by paginator emission. Public
`ParagraphBlock`, `TableBlock`, `LayoutBlock`, and `Section` stay unchanged.
The overlay preserves exact scalar ranges and the recursive `MarkedContent`
tree without mutating cached payloads. Each entry owns its diagnostics and
exact bounded font-resolution trace. Header and footer parts
with numbering, drawings, fields, hyperlinks, revisions, content controls,
generated markers, or other traversal-sensitive state bypass reuse. Supported
VML watermarks remain reusable because the part, complete section geometry,
resolved media bytes, and reusable context are all authoritative identity
inputs.

Facade-authored text boxes expose their selected DrawingML WPS branch to the
normal Word story projection after save and reopen. Rotation and horizontal,
vertical, or vertical-270 text direction therefore reach the same deterministic
layout boundary as retained producer text boxes. Section-aware watermarks keep
the existing selected-header projection. Authoring a watermark for an even
header does not change page selection policy, so layout observes it only when
the caller has enabled even and odd headers.

Positive section `w:gutter` allowances apply regardless of whether
`w:mirrorMargins` is enabled, folding into the top margin under `w:gutterAtTop`
(preserving the sign of an exact negative top margin) or the left margin
otherwise and narrowing body, table, header, footer, note and column-track
measures accordingly. Wrapping anchored drawings and floating tables placed in
headers and footers also register in `body_frame_wraps` so body lines wrap
around furniture that intrudes into the body band. Under
`RevisionView::Accepted`, header and footer paragraphs whose own paragraph mark
is deleted or moved away join into their immediately following adjacent
paragraph just like body paragraphs, bind provenance for joined parts and
bypass header/footer cache reuse.

Retained block and restart state share a 5,216-entry and 64 MiB ceiling.
Paragraph blocks receive 4,096 entries and 50 MiB, table blocks receive 32
entries and 2 MiB, header and footer variants receive 64 entries and 4 MiB, and
aligned restart page and checkpoint slots receive 1,024 entries. Restart
candidates have no independent byte partition. Admission uses checked
arithmetic across the current and transaction-pending paragraph, table, header
or footer queues plus the complete candidate, and rejects any state above the
64 MiB aggregate ceiling or on arithmetic overflow. The published and
transaction-pending queues use retained-capacity accounting for owned keys,
resolved part bytes, rows, cells, recursive cell blocks, watermark media,
diagnostics, font traces, and reflow buffers. Shared active references do not
duplicate the cache-owned allocation in retained-byte accounting. Eviction
follows insertion order without hit-time queue maintenance. Oversized entries
bypass retention.

Cache publication is a whole-layout transaction. A late error publishes none
of the staged paragraph, table, header, or footer entries. A hit replays
diagnostics and the font trace without changing insertion order, then rebinds
scalar provenance to the source node allocated for the current
`WordLayoutResult`. After success, active faces are retained in first-resolution
order and stale faces and entries are removed. This makes warm and cold pages,
font ids, font bytes, diagnostics, revision view, and resolved source provenance
equal.

The engine also records restart checkpoints for one safe section containing
ordinary context-independent paragraphs, safe paragraph note references, and
cache-safe tables. Multi-line prose, headings, `keepNext`, and `keepLines` are
eligible when pagination reaches a complete block boundary. An otherwise safe
paragraph may span one or more pages without invalidating the completed
recorded pass. A checkpoint exists only before a complete block at an empty
page boundary after the current and pending note queues have drained. A split
continuation finishes pages without recording a checkpoint. The first later
checkpoint is eligible only after the entire paragraph completes and the
existing note, wrap, and resolved state is clean. The paginator never records
one inside a table or a paragraph. It records the next block, page count, and
displayed header page number. Unchanged footnote, endnote, header, and footer
stories participate through exact retained-context equality. A changed related
story or body note-reference sequence uses the full paginator. Note-bearing
tables, backgrounds, fields, drawings, multi-section content, and any
unrepresented state also use the full paginator. A warm edit restarts at the
last checkpoint before its first changed block. It stops at the first safe page
boundary inside an unchanged suffix only when the complete retained context,
font-resolution trace, page count, displayed header page number, and exact
typed body suffix all match. Retained prefix and tail page frames keep their
`Arc` ownership through pagination. Newly paginated pages are allocated once.
Result-local Word provenance permits prefix restart after a body-length change
because source indices before the first changed block remain stable. It forbids
retained tail attachment for that change because every later body-index source
path shifts. The paginator therefore rebuilds from the safe prefix checkpoint
through the document end. A source-free layout or a sourced layout with equal
body length may still attach an exact retained suffix. Whole-body unchanged
reuse remains length aware.
One private lazy tri-state memo per layout supplies candidate body identities to
the unchanged-body, first-change, and common-suffix scans and to restart-record
publication. A fingerprint mismatch leaves its slot uncomputed. An exact match
still compares the complete serialized bytes, and publication moves an already
computed identity into the retained entry. The memo has one slot per candidate
body block, retains at most one exact identity per populated slot, and is
dropped before the layout returns. It does not change the persistent restart
cache envelope.
When restarted body pagination reaches the end, document-end endnotes are
flowed once from the final body page. An attached exact cached tail already
carries that content. If any
equality or capacity check fails, pagination continues through the normal full
path.

The same restart record retains aligned pristine and field-substituted page
pairs. Per-page substitution identity includes the actual instruction, stored
display, lock, relevant owner and target section-format facts. Its owned context
capacity is charged to the existing restart-cache byte limit. Unrelated source
fields are not copied into every page's identity. PAGE, NUMPAGES, and PAGEREF pages bypass reshaping only when exact page
content first recovers the retained pristine `Arc`, then page index, displayed
page number, total-page count, sorted bookmark targets, font trace, revision
view, and every substitution input compare equal. Field-free output shares its
pristine `Arc` directly. Field-bearing blocks still receive no pagination
checkpoint, so this optimization cannot widen the restart-safe region. Page
pairs and checkpoints occupy aligned slots inside the 1,024-entry partition, and
all pair payloads and exact inputs count toward the 64 MiB aggregate ceiling. A
mismatch reshapes the page. A bound failure drops the whole restart record.

The record also keeps the persistent font of each result-local `FontId` in its
published pages, charged with the record's other vectors. A retained final page
is restored only when this layout's final mapping, after carrier replay and
canonicalization, is the same sequence. Otherwise the newly remapped page is
published, and neither the retained pages nor any held result is rewritten.
The earlier restart guards already decline the cases tested, so this check is
a defensive refinement rather than a repair of an observed wrong font.

A thousand-page document with one safe page-boundary paragraph per page keeps
the complete restart record under these limits. Editing paragraph 500 through
the deterministic bundled-fallback facade paginates at most two pages, retains
at least 998 prior page-frame `Arc` identities, and produces a warm result that
equals a fresh layout exactly. The edit yields 999 paragraph-cache hits and one
paragraph build. A 1,025-page record exceeds the slot ceiling and uses the safe
full-pagination path.

Before every normal reusable layout, `FontManager::load_additional_fonts`
compares the ordered caller-font family names and bytes exactly. When that
authoritative comparison reports no change, the retained-work context compares
every other input without repeating the same font-byte pass. A changed set,
including equal-length changed bytes, rebuilds font-dependent state and cannot
reuse retained work. The retained context still owns the exact font bytes.

`Document::transfer_reusable_layout_from` builds the receiver input before it
takes anything. It moves the source's normal engine only when that complete
retained-work context is compatible. Failure preserves both engines. Success
does not clear either document's completed result cache, and the next receiver
mutation can reuse unchanged safe paragraphs from the transferred engine.
`Document::transfer_reusable_bundled_fallback_layout_from` applies the same
checked move to the private deterministic-base caller-font engine. The caller
must provide the exact font slice used by the receiver. Font order and bytes,
revision view, and every other retained-work input participate in
compatibility, and rejection preserves both engines.
`Document::transfer_reusable_bundled_fallback_layout_from_with_aliases` also
requires the receiver's exact bounded alias identity. The retained-work context
uses that same identity for every block and restart decision. A changed alias
mapping therefore cannot reuse work resolved under its predecessor, while an
equal mapping remains reusable.

The low-level Word engine keeps its existing `LayoutResult` entry points and
discards provenance there. `layout_document_with_provenance` and
`layout_document_deterministic_with_provenance` allocate one immutable source
table before layout and return it with the positioned output as
`WordLayoutResult`. Repeated header and note layout reuses the same node rather
than allocating per page. Source metadata does not change shaping, pagination,
font selection, or rendered bytes.

`WordLayoutResult::body_layout_fragments` also resolves one zero-based direct
body item to its placed point-space extents. Each `WordBodyLayoutFragment`
records one-based physical and displayed page numbers plus top-left `x`, `y`,
`width`, and `height` values in points. Paragraph fragments use the placed flow
box, including empty and image-bearing lines. Table fragments use the union of
the rows placed on that page, including repeated header rows. A page-spanning
item therefore owns one fragment on every occupied page. Body-level content
controls aggregate the blocks projected from that direct body owner. Preserved
unlaid content remains addressable through an empty fragment slice.

The body owner is a private result-local overlay on shared layout blocks.
Structure assignment synchronizes an owned paragraph's captured semantics after
assigning its physical paragraph or list identity. Paint and page continuations
consume that exact assigned identity. A present companion remains authoritative,
including an explicit absent identity at other publication boundaries.
`PositionedElement` and the renderer input remain unchanged. Recorded restart
state retains the sidecar with its exact pages, accounts for its capacity under
the existing aggregate cache ceiling, and combines cached prefix and suffix
fragments with newly paginated fragments. Warm and cold provenance results are
therefore equal without moving rendered output.

For ordinary horizontal body text across Word compatibility modes
(including legacy modes below 15 and tracked revision paragraphs),
an exact line height resolved directly or through a style places
the baseline at `0.8 * height`, a minimum line height larger than
the natural height places the baseline one natural descent above
the line bottom, and a compressed proportional line scales the
natural ascent by its spacing factor. This placement applies to
qualified painted lines of ordinary text with natural alignment
outside the document line grid (one resolved face and size for
minimum and compressed heights). The paint policy uses the
established measured advance.

### Word revision views

Word author style draws filled margin bands for qualified ordinary
horizontal body insertions with automatic hyphenation disabled.
The renderer matches each painted line to the projected text and
uses the insertion ranges to select the edited line bands. The
first and last edited lines include their applied adjoining spacing
when they reach the paragraph boundary. Touching bands merge within
the same page and column. Bounded output and reflow use the same
ownership and geometry.

Word underline elements with an omitted style value inherit the
style from the applicable run formatting. With no inherited
underline the renderer leaves the text undecorated. The source
property and its additional attributes remain available to the
Word writer, including after an unrelated run-property edit.

The native render options, Python rendering methods, and CLI PDF and image
commands select the same accepted or tracked view. Accepted is the default.
The selected view determines pagination before page indices or ranges are
validated, so tracked content can add pages. Unknown view names fail before
output is created. HTML and Markdown conversion do not accept the tracked
rendering selector.

Explicit tracked editing writes independent run and paragraph-mark revisions.
The accepted view omits deleted text. Rejection restores it from the original
run content. When deleting the final body paragraph's contents, the required
end mark remains. Structural revisions use row properties for a row or all
the rows of a table. Qualified cell markers belong to the direct cell
properties. The accepted view and resolved package retain the authored table
grid and transfer the removed cell's span to the preceding surviving cell, or
to the following one for a leading removal. A row with all its cells removed
contributes no geometry. A table with all rows removed leaves its surrounding
story content in place. When last-cell resolution removes the sole body table,
it supplies one empty paragraph before the section properties. Implicit row
or table removal refuses atomically if it would discard unrelated opaque
source from the row, table, or their containing controls.

Explicit tracked property authoring records `w:pPrChange`, `w:rPrChange`,
`w:tblPrChange`, `w:trPrChange`, `w:tcPrChange`, and `w:sectPrChange` at each
matching physical owner with one prior-state snapshot in schema child order.
Paragraph and numbering revisions own only base paragraph properties, keeping
current paragraph-mark run properties and section properties in place and out
of the prior snapshot. Standalone row and cell property changes resolve cleanly
when their table carries no unqualified `w:tblGridChange`, while tables with
pending grid geometry retain existing full-grid custody. Paired inline and
whole-paragraph moves emit distinct source and destination revision IDs,
ordinary `w:t` text inside `w:moveFrom`, matched range endpoints, and one
deterministic move name. Whole-paragraph moves place each range start inside
its paragraph after `w:pPr` and each range end immediately after the closing
paragraph tag. Accepting or rejecting any selected member of a qualified pair
consumes both sides and all four endpoints atomically, while unmatched,
duplicate, or intersecting move ranges refuse before publication.

Checked Engine entry points prepare deferred revision Fields on a layout-only
clone before source registration and REF or SEQ planning. Existing borrowed
resource admission precedes recursive work, and preparation errors propagate.
Revision-free inputs stay borrowed. Revision source registration, snapshot
derivation and layout share the prepared owner. The caller's raw XML remains
authoritative and unchanged. Complex dynamic fields (`PAGE`, `NUMPAGES`,
`SECTION`, and `SECTIONPAGES`) whose `<w:fldChar>`, `<w:instrText>`, or
`<w:delInstrText>` tokens remain in preserved run `extra_xml` across `<w:ins>`,
`<w:del>`, or mixed revision boundaries are tagged for live pagination in both
accepted and tracked views. When such a field closes at `<w:fldChar w:fldCharType="end"/>`
inside an active result context with no cached display text (either because
`separate` was omitted or because the result span is empty), layout emits a
synthetic live-evaluated placeholder run inheriting the closing run's styling
and tracked revision marks.

Accepted paragraph-mark joins carry the original paragraphs' selected typed
runs into one shaping flow. Each part retains its real paragraph node,
node-local Field indices and Unicode-scalar source counter. Field computation,
current cache authority, locks and ordinary normalization follow the same path
as unjoined paragraphs, before stored results expand for shaping. The receiving
paragraph supplies paragraph properties, geometry, numbering and navigation.
Its equations and bookmarks use its own local run boundaries. Hyperlink lookup
and drawing ownership use each original part, including the actual child textbox
bindings. The receiving body-fragment placement does not relabel prefix glyphs.
Joined multi-owner blocks bypass the one-source paragraph cache and preserve
per-item text, Field, note and reflow sources through painting. Ordinary cache
keys and source rebinding remain unchanged. Exporter-flattened run indices are
not physical source or Field identities.

`LayoutInput::revision_view` selects the accepted or tracked projection before
Word text shaping. One ordered projection combines ordinary runs and typed
revision wrappers at their preserved boundaries, including nested wrappers and
revisions inside hyperlinks. Inline content controls join that projection at
their raw paragraph position, including revisions directly inside the control
content. A content control nested in an insertion or move destination is read
from the revision's typed paragraph projection and retains the same order.
Block-shaped paragraph, table, row, and cell children below an inline content
control remain raw and do not enter accepted or tracked layout. The
same projection applies to body, table, header, footer, footnote, and endnote
paragraphs. Accepted layout includes insertions and move
destinations and omits deletions and move sources. Tracked layout includes both
sides. `LayoutInput::revision_style` defaults to `RevisionStyle::Plain`, which
forces single underline on insertion and move destination text and single
strike on deletion and move source text while retaining other resolved
formatting. `RevisionStyle::Legal` requires the tracked view. It paints
insertions blue (`0000FF`) with double underline, deletions red (`FF0000`)
with strike, and moves green (`00A000`) with strike for the source and double
underline for the destination. Nested revision text takes the innermost colour
while retaining inherited decorations. This paint never changes stored XML.

`RevisionStyle::WordAuthors` gives tracked insertions and deletions across main
and secondary stories (headers, footers, footnotes, endnotes and text boxes) a
document-local author color, and paints move sources and move destinations in
Word move green (`2C6234`), using single underline on insertions, single strike
on deletions, double strike on move sources and double underline on move
destinations. The palette
follows the first content-bearing modeled appearance of each author in main-story order
followed by secondary stories in deterministic order and matches the observed
Word colors for the first twenty participants. A returning author keeps the
earlier color. The tracked PDF CLI may use this style by default after the
frozen qualification gate. Explicit plain and legal rendering remain selectable.
Character, paragraph and table cell shading (`w:shd`) resolve non-`nil`
background fills, `w:val="solid"` foregrounds, `pct5` through `pct95` and hatch
pattern blends, applying ECMA-376 theme tint (`0xFF` unchanged, `0x00` white)
and shade when theme selectors are set and falling back to explicit 6-hex
literal fills otherwise. Character shading maps into a run highlight when no
explicit `w:highlight` is set. Paragraph, table, cell and page borders resolve
`w:themeColor`, `w:themeTint` (ECMA-376 convention) and `w:themeShade` from
preserved edge attributes, falling back to literal border colors. Automatic run
text color contrasts against dark run, paragraph or cell shading. Empty
next-page and continuous section-break marker paragraphs coalesce in tracked
view even when carrying `w:sectPrChange`.


A legal paragraph change bar takes the first visible revision colour, then a
revised paragraph mark, with property-only changes using black. Empty revision
runs do not choose the bar. `ParagraphBlock::change_bar` stores its optional
colour. Revision change bars render in the left margin at `0.72 pt` width
at `max(margin_left - 36 pt, margin_left / 2, 0)` (36 pt before the text margin
on wide margins such as 3 cm A4, and centered in margins of 72 pt or less),
matching Word All Markup. Under `RevisionStyle::WordAuthors`, upright
main-story and header/footer paragraphs holding
insertions, deletions, moves, run-property changes (`w:rPrChange`),
paragraph-property or numbering revisions (`w:pPrChange`, `w:numPr`),
section-property changes (`w:sectPrChange`), or paragraph-mark revisions
(including paragraphs with borders, content controls, fields, multilingual text,
or active comment ranges and references) and upright main-story and
header/footer table rows
holding revised paragraphs or tracked table, grid, row, or cell structural
revisions (`w:tblPrChange`, `w:tblGridChange`, `w:trPr` `w:ins`/`w:del`/
`w:moveFrom`/`w:moveTo`/`w:trPrChange`, and `w:tcPr` `w:cellIns`/`w:cellDel`/
`w:cellMerge`/`w:tcPrChange`) merge contiguous vertical `0.72 pt`
margin bands per page, story, and column track, and tracked list markers whose
paragraph mark carries `w:ins` or `w:del` inherit the revision author's colour
while `w:moveTo` and `w:moveFrom` paint in Word move green (`2C6234`), with
continuous underline, double underline, strikethrough or double-strikethrough
across the marker and its separator. `NoteLayout::revision_ranges` retains range and colour pairs
through note continuation splitting. Render-context, paragraph, table and
field substitution identities include the style, so plain and legal warm
results match fresh layout across body and related stories and caller font
paths. Underline vertical placement and stroke width derive from the resolved
face's TrueType `post` table (`underlinePosition` and `underlineThickness`,
scaled by `font_size / units_per_em`) when present, with fallback to
`baseline + descent * 0.3` and `font_size / 18` when unavailable. Double
underline uses centre offset `max(font_size / 12, 1.5)` in points. Body, notes
and annotation text share this geometry.

In `RevisionView::Tracked`, when the document holds active referenced comments
(matched in `word/comments.xml` via `Engine::set_comments`) or tracked table
cell deletions (`w:cellDel`), layout reserves a
right-hand Word markup margin after pagination and field substitution. Every
page uniformly scales its existing body elements into a top-level group
preserving exact unscaled pagination (`scale = (page_width - 10 pt) /
(max(page_width - margin_right, 0.5 * page_width) + 9 pt + 257.2 pt)`,
centered vertically), paints a `#F2F2F2` right markup band (`band_x0` at
`9.0 pt` past the unscaled text right edge to `page_width - 9.0 pt`) and pastel author-tinted
highlight rectangles behind commented body spans (before the scaled page group
for unshaded spans, or inserted directly above overlapping table-cell and
paragraph shading inside the scaled page group while remapping paint policy
root indices so shading never covers comment highlights),
draws `0.18 pt` author-accent anchor brackets and dashed connector lines
entering each card at `6.12 * scale` below the card top (with card bounds
`band_x0 + 22.33 * scale` to `band_x1 - 4.55 * scale` and horizontal text
padding `4.55 * scale`), and stacks non-overlapping bordered comment cards
(`Commented [InitialsN]:` for top-level comments and
`Commented [InitialsNRm]:` for `commentsExtended.xml` replies, emitting
numeric-only `Commented [N]:` / `Commented [NRm]:` whenever `w:initials` is
absent or blank, flattening
multi-level reply chains onto their root comment for numbering, sorting and
resolution inheritance, dimmed to `#BFBFBF` including underline and
strikethrough decorations when resolved, and separating
overflowing cards from the top of the band when total card height exceeds band
height) together with
white-filled, author-bordered
`"Deleted Cells"` revision cards anchored to rows carrying `w:cellDel`
(using the section's actual page number across lazy sections, deduplicated per
adjacent same-author cells on a row and omitted on repeated
headers and split continuations). Author colors share the Mac Word
`WORD_AUTHOR_PALETTE` order starting at crimson (`#D13438` / `#F8DCDD`) and
blue (`#0078D4` / `#D5EDFF`), using `#DEDAFA` for Indigo pastel fills, seeded
by tracked revision authors (with mark-only numbered paragraph-mark revision
authors appended after authored run revisions). Resolved comments (`w15:done="1"`) paint faded
pastel body highlights while keeping body vertical brackets at full saturation,
and body comment highlights and brackets take glyph height
(`line.ascent + line.descent`) rather than proportional line spacing. Table-cell
comment anchors include cell vertical alignment (`Center` and `Bottom`) offsets.
Multi-paragraph comments start each paragraph on a new card line, preserve
interior blank paragraphs while trimming leading and trailing blank paragraphs,
project comment body runs in accepted view (omitting `<w:del>` runs), extract
field results, symbols, no-break hyphens and ruby base text inside balloons,
resolve the bold prefix by cascading `BalloonText` through its `basedOn` chain
(falling back to `Times New Roman` bold when `BalloonText` is absent or specifies
no font), number top-level balloons in top-to-bottom visual `card_anchor` order
so overlapping or multi-paragraph comments match Word's sequential numbering,
and resolve comment body paragraphs and runs through their own `<w:pStyle>`
merged with per-run `<w:rPr>` script-aware family (East Asian, Complex Script,
High-ANSI, and ASCII slots with `bCs`/`iCs`), bold, italic, text color,
underline, and strikethrough styling (defaulting to the document theme minor
Latin font, `Times New Roman` when theme is absent and `docDefaults` supplies an
unfonted `rPr`, or `Aptos` otherwise). Open comment ranges entering or spanning
across table cells and consecutive tables propagate interior highlight anchors
onto every covered cell paragraph without mutating cached tables. Clean
documents, `RevisionView::Accepted` layouts and documents with only
unreferenced comments remain completely unscaled.

An ordinary direct-body comment spanning separate paragraphs on one
physical page uses its verified terminal line for the balloon and dashed
leader, including when the opening or closing body paragraph wraps onto multiple
lines. The source
must hold one modeled start and one end physically followed by its matching
reference inside a later insertion or direct run. The tracked run projection supplies
that reference, and the placements retain their original body paragraph
identities. Self-contained single-paragraph multi-line comments (including in
table cells) anchor their balloon and dashed connector at their
`commentRangeEnd` line rather than Line 1, and cross-page comments place their
balloon on the page carrying `commentRangeEnd`. A preserved inline control
child that could contain another marker leaves the existing placement in
effect. Point references, ambiguous or incomplete same-page multi-paragraph
endpoints, distinct end and reference positions across separate paragraphs, and
other same-page multi-paragraph story owners keep the existing placement. Reply
grouping and order, body layout, accepted rendering and OOXML serialization
keep their existing behavior.

In the accepted view, a body paragraph whose mark is deleted or moved away
joins the next direct body paragraph when no section break or intervening
block prevents the join. A joining paragraph with no accepted content leaves
no line, list label, outline entry, page break or spacing. Retained content
is laid out with the following paragraph's properties and shares its line.
The tracked view retains both paragraphs. Accepted table layout leaves out
deleted or moved-away rows, including nested rows and rows inside controls,
and leaves out a table whose rows are all removed. Remaining row source paths
keep their model indices. Warm layout does not reuse a table cache when a row
is removed from its accepted projection. A qualified full-grid cell insertion
uses the active split grid and inserted row in the pending accepted view.
Rejecting the complete group restores the previous grid and corresponding
row and cell spans. The tracked view continues to show the revision rows.

A compared picture replacement holds deleted and inserted drawings in the
tracked view. The accepted view shows the edited media and the rejected
document shows the original media. A final table followed by a paragraph
keeps row, cell text, and paragraph-mark revisions on their owning elements.
Resolving either side preserves the paragraph and mark properties of the
paragraph before the change, including after a final paragraph move.

Provenance ranges are local to this selected projection. The field model's
`Field::projected_text` decision is the single owner of whether a field cache
advances a run's projection offset, which prevents repeated cached and literal
text from producing a plausible but false range. Field display glyphs remain
unattributed even when a parsed complex cache contributes to later offsets.
Logical mixed runs reach this projection in authored child order. Text and
Unicode symbols contribute ordinary text spans. Tabs and typed line, page, and
column breaks retain their exact positions, pictures contribute the established
drawing element, and fields contribute one cached display. Schema-required
physical run splitting does not change that logical order. Deterministic font
mode is the acceptance path for the resulting PDF.

Inside ordinary or nested table cells, page and column run breaks emit no
inline item. Text on either side joins without an added line or space, and the
row retains its no-break height. Line breaks remain line breaks. Form feed and
vertical tab in a field display follow the same cell policy. Body page and
column transitions remain intact. Layout leaves authored break XML unchanged.

Word body pagination requires all lines under keep-lines, up to two opening
lines under widow control, and all three lines for a three-line paragraph
without an internal page break under widow control (because neither `1 + 2`
nor `2 + 1` satisfies both orphan and widow minima). Continuation splits of
multi-page paragraphs under widow control likewise pull one line forward when
an overflow split would leave a single trailing widow line. If both constraints are disabled, one
opening line suffices, including when a paragraph has exactly two lines.
Keep-with-next and continuous-column opening measurements use the same
minimum. In regular single-column body flow, a two-line opening with
widow control disabled can keep its last line with its immediate
one-line successor on the next page. If the whole pair of paragraphs
does not fit, the current page can keep the first line when the last
line and the successor fit together on the next page. The split applies
to flow groups without wrapping objects. Explicit authored breaks retain
their own precedence.

Ordinary main-story paragraphs can retain Word text-wrapping breaks
as direct raw children. Layout projects verified empty break elements
at their stored run boundaries, with one line break item for each
element. The source element stays in its original slot.

Line breaking records the exact explicit break that ended each `LayoutLine` as
`ForcedBreakKind::Line`, `Page`, or `Column`. Word pagination splits a paragraph
immediately after a page-marked line when continuation content exists, before
widow and keep decisions can move that continuation back onto the same page.
Overflow splitting chooses the earlier of the next page break and the number of
lines that fit, then applies the same rule recursively. A trailing page break
has no visible continuation to move. Its synthetic empty continuation records
one page transition for the immediately following block. In regular
single-column flow, the ordinary paragraph on that empty page drops its
before spacing when the body flow group has no wrapping objects. A paragraph with its own page-break-before keeps its
separate spacing policy. In single-column Word body flow, a lone synthetic
continuation without items, paragraph
shading, borders, drawing clearance, anchored objects, list formatting,
line numbering or continuation comment anchors adds no line or after-spacing,
body fragment, or revision change bar. The opened page and all source paint
before the break are preserved. A following authored blank paragraph keeps
its normal flow geometry. A paragraph-level
`pageBreakBefore` on that block consumes the existing transition instead of
creating an empty page. Intervening blocks, visible continuation formatting,
line or column breaks, and section boundaries clear or prevent that state.
Line breaks remain line-only, and column breaks remain distinguishable without
becoming page breaks while layout is single-column. Body fragments, page
fields, cross-reference targets, PDF, and raster output all consume the
resulting shared page sequence.

A tracked paragraph with visible revised content or a property-only revision
carries a changed marker into pagination. Visible-revision detection follows
the same typed paragraph projection through revisions inside controls and
controls inside accepted revisions. Modeled property revisions on a direct run
inside control content also mark the owning paragraph. Every page fragment of
that paragraph draws one solid line outside the text margin, on the right for
odd pages and on the left for even pages. The marker does not affect text
placement. Existing render methods select accepted layout and retain the normal
and deterministic caches. Option-taking tracked renders are uncached.

### Word section geometry and page numbering

Each body section carries its own resolved page width, page height, orientation,
margins, gutter, columns, header and footer distance, title-page state, and
break type into pagination. A positive `w:pgNumType/@w:start` resets the
section's displayed sequence without changing the one-based physical output
page identity. `PageFrame::page_number` is physical and
`PageFrame::displayed_page_number` drives PAGE substitution plus first, even,
and default header or footer selection.

**A paragraph's `w:sectPr` ends its section.** It governs that paragraph and
every block since the previous break, and the body `w:sectPr` governs the
blocks after the last one (ECMA-376 17.6.17 and 17.6.18).
`main_story_item_sections` resolves that owner for each main-story block once,
and the block is broken to that section's measure and grid. Word writes a
section this way whether the break sits on its own empty paragraph or on the
last paragraph of content.

One private story variant selects header, footer and watermark together. A
selected blank or missing first/even story stays blank. Section-start parity
and same-type inheritance follow ECMA-376 17.10.1, 17.10.5 and 17.10.6.
Each physical page
prepares its selected furniture before calculating the body band. Continuous
sections that share the same page size, left margin, top margin, and body
orientation stay on the same page across column-track, bottom-margin, and
non-mirrored right-margin changes when the band uses ordinary top-aligned
unrotated flow.
Paragraph
spacing, border-group gaps and flowed table rows are priced once and painted
from the same prepared blocks and placements. Nonnegative top and bottom
margins, including zero, clear actual selected flow. A negative side uses its
absolute written distance and permits overlap.

Before laying out or rendering pages, `validate_section_page_geometry` refuses
explicit section page widths or heights that are non-positive or exceed the PDF
1.7 MediaBox maximum of `288,000` twips (`14,400 pt`), explicit margins whose
absolute value exceeds `288,000` twips or equals `i32::MIN`, and sections whose
resolved printable width or height is non-positive or non-finite. Omitted
`w:pgSz` and `w:pgMar` elements continue defaulting to US Letter (`612 x 792 pt`
with `72 pt` margins).

Written, mirrored section geometry remains the reference for page and margin
anchors, furniture and page/text borders, except explicit page-offset axes
inside ordinary positioned header/footer paragraph frames. Those offsets use
the actual frame origin independently per axis, matching the qualified native
Word frame controls. Paragraph axes retain their actual paragraph origin.
Page alignment retains its existing section-page basis pending native alignment
qualification. Unframed and table-cell page anchors retain section-page offsets.
The effective body band controls
body fit, columns, vertical alignment, line numbers and note reservations.
Paragraph-relative anchors use their actual owner origin, including owners
inside table cells and ordinary frames. Positioned tables, frames and drawings
do not themselves consume flow height. Their wrap reservations can change the
height of surrounding flow and therefore its clearance.

Floating furniture tables use the existing within-page overlap policy. Each
physical table settles once against prior tables in story order. Its whole
settled rectangle supplies every row, wrap reservation and paint position.
Floating ownership and table-only overlap follow ECMA-376 17.4.56 and 17.4.57.
Drawings and ordinary frames do not enter the table-only overlap relation.
Same-story ordinary header/footer flow retains its existing paragraph-frame obstacle policy except for the finite exact-text footer domain below.
Tables and drawings retain their own wrapping policy. Selected prepared frame
rectangles reserve actual intersecting main-body bands through the existing
body wrap policy. Paint and body obstacles share one physical rectangle on
written page geometry, including footer and selected first/even/default stories.
Touching and disjoint bands do not reserve body text. Floating frame paint
never becomes ordinary furniture flow height.

Adjacent paragraphs with equal ordinary `framePr` values form one positioned
group anchored to the first following non-frame paragraph. Frame content keeps
its source and field identities and emits once. Ordinary header/footer frames
retain authored vertical-anchor presence. In this qualified furniture context,
Word16.114 observations resolve an omitted vertical anchor on the written
margin basis, while explicit text uses its actual following story paragraph.
The documented generic MS-OE376 text default does not predict that observed
context. Omitted horizontal anchors use the text/column basis. Imported
attributes and general body-frame/drop-cap semantics remain unchanged. A nonzero height with absent height rule uses Word's atLeast behavior,
and zero height is automatic. Explicit values remain authoritative. Imported
attributes are unchanged. Drop and margin drop-cap modes keep the existing
unsupported fallback and do not enter ordinary positioned frame layout.

Ordinary horizontal furniture frames have a finite exact-text policy. The complete group requires explicit positive fixed width/height and exact height rule, nonnegative explicit offsets, supported anchor tokens, no alignment, anchor lock or nonzero wrap distances, and absent/around square wrapping. Only namespace declarations may remain as extra attributes. Every paragraph must retain its own finite positive style-resolved exact height, actual lines of that height, finite ordinary text and no field, note, hyperlink, baseline shift, border, anchored object or private field/annotation occurrence. The complete priced group must fit the declared height. Unknown or unavailable state and every present anchor lock retain the old path, including explicit false and unknown lexical values that the typed reader maps to the same false value.

Within that domain, paint uses0.8 times each paragraph's authored exact height without changing font size, glyph metrics, advances or line boxes. Rotated body paint retains its existing separate policy. A qualified footer with explicit text anchor and positive authored y selects min(raw_y,page_height-declared_height) only for positive bottom overflow of a finite horizontally contained rectangle. Header, other anchors, aligned, nonexact, oversized, negative and unsupported cases retain prior placement. This is a bounded intended geometric policy, not a universal Word-origin or export-quantization law.

When the document-wide story inventory is unavailable, layout reads
an already loaded header or footer through its own qualified part
root. The same story projection resolves its direct children,
including body-level controls and tables, before measuring furniture.
The selected variant and margin rules still determine body clearance.
The part's original XML stays in the package, and the public story
inventory and writer retain their own source requirements.

The same final rectangle is stored for paint and main-body clearance. In compatibility mode 15 and later, qualified text footers also offer that exact square obstacle to their own flow for fitting and overflowing placements. The existing legacy layout profile (absent or below 15) skips only this own-footer reservation. It retains the frame rectangle, bottom containment and main-body obstacle, and follows the same selected footer variant. Existing real reflow recomputes origin, paragraph bands and reservations, accepting only the existing stable state or retaining the32-candidate repeated-state refusal. Frame content itself is not flow height. There is no paint-only displacement or second rectangle.

Native Word parity remains unqualified for seven observed ordinary furniture-frame
cases. Retained predecessor margin, omitted and page vertical-anchor controls
in both header and footer have a0.551202pt maximum measured edge difference,
exceeding the unchanged0.5pt criterion. The retained explicit-text-anchor footer
comparison has off-page library frame paint and ordinary footer text144pt left
of Word's position. The finite intended repair above remains subject to the original same-source
metrics and lifecycle gates. Earlier own-story-ignore failures remain actual
failed evidence, rather than a general Word compatibility guarantee. Authored offsets and nominal11pt/16pt source fonts
remain authoritative. In-progress S96.1 F-X288 owns the user-approved seven-case
release carry, and Issue424 remains open. This boundary does not extend to
body frames or drop caps, alter the original failed measurements, or waive
other native/schema qualification. Row-split differences are separate.

Pinned LibreOffice 26.2.5.2 can position the main story differently for selected
first/even stories, floating furniture tables, omitted frame anchors and
Center/Bottom or exact tbRl body alignment. These controls retain the qualified
Word behavior above, including effective-band composition with section
alignment under ECMA-376 17.6.23. Their per-oracle numeric mismatches remain
explicit compatibility limits. A source-supported disposition preserves the
measurement and asserts the Word side, without fitting a LibreOffice offset or
inferring its internal cause. Other furniture, font, paint and operation
qualification remains separate, and unexplained mismatches remain blocking.

Preparation always starts from original shaped source blocks. A footer accepts
only a stable bottom origin and complete prepared line/obstacle/placement
state. Repeated states and the internal 32-candidate work bound return a
section/page-qualified layout error through the fallible engine. The work bound
is termination protection, not proof of convergence. Furniture line reflow
separately permits at most32 original-source rebreaks per paragraph. Required
reservations recomputed from every resulting content band must match those
supplied to the line breaker. Transitive top-and-bottom clearance advances only
intersecting lines, retaining earlier text above a later object. Later gaps
remain private beside raw Word-restored line metrics. A borrowed private paint
view applies each gap to the content origin before glyphs, highlights, links,
rich text and logical field reconstruction. The same gap totals price borders,
change bars and following flow once. Body pagination retains its established
two-pass approximation and failure policy. Failed reflow does not publish
guessed last-candidate paint. The legacy low-level signatures and
positioned-furniture failure policy remain compatible, while ordinary flow
clearance and spacing use the shared pricing.

Fresh endnote continuation pages use the same selected furniture preparation,
effective band and painting as body/footnote pages, with continued physical and
displayed numbers and original source/field identities. Endnotes retain their
existing single-column top-flow policy. Reusing the final body page consumes its
actual remaining band. Alignment moves current-page body fragments with the
painted body, rotating the displacement vector for vertical sections. The
final-page fragments are published after that alignment completes.

Columns reach pagination. `sect_pr_to_geometry` resolves one track list per
section, either equal-width tracks from `w:num` and `w:space` or explicit
tracks from the `w:col` list when `w:equalWidth` is `0`. **A section that
resolves to one column bypasses the track arithmetic entirely** and keeps the
exact content-width expression it evaluated before columns existed, because a
reassociated `f64` there moves every recorded baseline in the workspace without
changing anything a reader could see. The body fills track `n` before track
`n+1`, moves to the next page when the last track overflows, and draws a
half-point rule at each inter-track midpoint when `w:sep` is set. An explicit
page break leaves the remaining tracks empty. A section with tracks of
different widths still breaks its later tracks to the first one's measure.
General balancing and unequal track measurement are F-269c follow-ups in
`docs/hld/14-development-backlog.md`.

Ordinary horizontal continuous sections can change column tracks (including
unequal column widths, column separators, ordinary non-floating tables,
anchored drawings, and sections carrying `w:pgNumType w:start`) and non-mirrored
margins inside a page with fixed paper size. The active band
starts below the deepest prior track. A closing multicolumn band uses a
bounded fit probe built on the ordinary paragraph paginator. Content
that overflows takes the page's available height and balances the closing
remainder. An authored column break advances the track and preserves
the continuation's relative line spacing. A section marker without
paintable content preserves a body location at the closing band boundary.
Page furniture remains with the section that first places content on the
physical page. Page-range requests use the full pagination path when the
column configuration changes across a continuous section.

A leading empty continuous section may share its physical opening
page with the following single-column section when paper size stays
fixed and the following top margin increases, including in documents with more
than two sections. This opening-carrier path
excludes documents with body notes. The opening section owns the initial furniture and footer clearance, while following
body text uses its own horizontal margins. A measured ordinary
or exact empty-carrier advance places the first body baseline. Retained
paragraph root attributes preserve Word editing identifiers. The emptiness
check distinguishes these attributes from retained paragraph children.
Page-anchored tables use the physical sheet on either side of the
transition. Later physical pages take the following section's own
margins and furniture. The bounded path consumes the same group
pagination and source ownership.

Paragraph frames retain `w:sz` eighth-point stroke widths. A double border
occupies three stroke widths. Each edge measures its `w:space` clearance to
the inner band, and horizontal paragraph bounds include a1.5point allowance
before side clearance. Corresponding double bands meet at corners, with
horizontal edges owning corner paint. Top and bottom bands consume paragraph
flow through the existing line metrics, including fit, keep, split, table and
note measurements. Glyph and highlight geometry uses the content band below
the top padding. Wrap reservations use that same content origin on every
re-break and restore frame padding once. Page-border geometry stays separate.

Adjacent identical frames with matching indents and no between edge form one
outer frame. Transient layout clones remove the facing bands while retained
cache blocks preserve complete borders. Ordinary paragraph spacing keeps its
maximum or compatibility-additive policy. Private group metadata bridges the
vertical sides across the priced gap in body, cell, header, footer and note
paths. Split frames draw the top on the first fragment, verticals on every
fragment and the bottom on the last. Group bridges do not cross page starts.
Stored source and opaque border properties remain unchanged by rendering.

`w:pgBorders` draws through the shared border-edge renderer. With
`w:offsetFrom="text"` the rectangle is the margin box and each edge's
`w:space` pushes it outward, which is what that renderer already does. With
`w:offsetFrom="page"` the same distance is measured inward from the page edge,
so the rectangle is inset here and the edges carry no further offset.
`w:display` selects `allPages`, `firstPage` or `notFirstPage` against the
section's own first page, and `w:zOrder="back"` draws the frame before every
other element on the page while the default draws it after.

That renderer draws `dashed`, `dotted`, `dotDash` and `dotDotDash` with a dash
pattern and `double` as two lines. A style without a pattern of its own draws
as the nearest one, `dashSmallGap` as `dashed` and `dashDotStroked` as
`dotDash`, and every other line style, `triple` and the `thinThickThin` family
included, draws as one solid line. A picture border such as `apples` has no
line to draw, so it draws nothing, while every `ST_Border` token, picture
borders included, survives an edit and a save.

`w:lnNumType` numbers body lines in the margin. The number is right-aligned
`w:distance` clear of the track it labels, defaulting to Word's automatic
quarter inch, shaped at nine points through the deterministic font manager and
printed at each `w:countBy` multiple. **Line numbers are a page artifact and
are excluded from the PDF reading order**, wrapped in marked content with no
structure identity, because they are furniture rather than prose. `newPage`
restarts on every page, and `newSection` and `continuous` both run on from the
section's `w:start`.

`w:vAlign` moves the body band after its blocks are placed. `center` and
`bottom` translate it by half of the unused vertical measure or all of it.
`top` is the existing behaviour and takes the untouched code path, and so does
`both`, which preserves its source value, lays out as `top` and emits one
diagnostic per section. True vertical distribution is a named follow-up.

`w:mirrorMargins` swaps a page's left and right margins on an even **displayed**
page rather than an even physical one, so a section that restarts its page
numbering mirrors the sheets a reader sees. The gutter is folded into the
inside margin, or into the top margin when `w:gutterAtTop` is set, before the
swap, so one swap puts it on the binding edge of either page. Mirroring does not
change the text measure, so nothing re-breaks. `w:paperSrc` and the book-fold
settings reach the model and the package and change no page geometry at all.

A section without a restart continues after the preceding section's displayed
last page. Overflow endnote pages continue after the final body page for fresh
and restarted pagination, including a restarted final section. Pagination field
values inside notes follow their unique body reference owner rather than the
physical page that prints the note. PAGE uses its actual source section number
format and PAGEREF uses the qualified target section number format. Physical
page identity, displayed integer and formatted text are separate facts.

Layout substitution and eligible saved-cache updates share the doc-hidden
`format_page_field_result` policy in the existing layout engine. The companion
`section_page_number_format` and restart projection share one private effective
numbering provider. It writes the section inside the reader's isolated Word
namespace envelope. The section writer sees that envelope during emission, so
retained geometry and direct page numbering use the same qualified context.
The provider qualifies the modeled first owner before admitting direct Word
numbering duplicates. For the imported duplicate recovery qualified against
Word, later explicit format and start attributes independently replace those
values, while omitted attributes and empty elements retain prior values.
The model, getters, authoring and serialized source keep first-owner authority
and exact opaque duplicate order. Nested prior sections and bound foreign
lookalikes, explicit no-namespace lookalikes and unprefixed attributes do not
participate. An unqualified modeled owner cannot borrow a
later qualified duplicate. Unknown formats remain unsupported even if a later
token is supported, and chapter state remains unsupported. Invalid later
start, an undeclared prefix on consumed numbering or reader failure discards
partial recovery, retains
stored display with diagnostics and uses the legacy modeled start for
compatibility pagination. Explicit later starts use the existing u32 domain
and zero behavior. Single-owner compatibility remains unchanged.
Qualified absence selects decimal and no restart, including the implicit final
section that pagination supplies when body sectPr is absent.

The supported section formats are decimal, lowerRoman, upperRoman, lowerLetter
and upperLetter. Explicit numeral switches or numeric pictures override a
supported section numeral style. Character-only switches and MERGEFORMAT or
CHARFORMAT retain that base, with existing numeric-picture then ordered general
format stages. Roman output is bounded to 1 through 3999. Alphabetic page fields
repeat letters, so 26 is Z, 27 is AA, 28 is BB, 52 is ZZ and 53 is AAA, with a 4096 character
bound. These are library support limits rather than native Word maxima. Ordinary
NUMPAGES, SECTION and SECTIONPAGES defaults remain decimal.

Page-number capture closes the actual URI-bearing inherited alias, default and
producer bindings into its existing raw owner before source scope is lost.
Both Empty and Start forms and opaque duplicates retain payload and source
order. Verified ordinary canonical-w bytes stay unchanged. Producer-w bindings
stay child-local when generated section attributes use a protected alias. Read,
formatting and start edits do not rewrite format or opaque source metadata.

Both ordinary and multilingual substitution consume the same per-placement
formatted field values, including instruction and actual note-reference owner.
Strict page-family instruction admission also runs before deferred placeholder
selection, so a missing PAGEREF operand retains its stored display and diagnostic
instead of disappearing before pagination. Locked owners keep their existing
cache policy. The direct multilingual consumer preserves empty carrier metadata
and publishes multiple shaped spans with existing visual bidi ordering at finite
natural width and no wrap. It does not add a Word producer or body reflow path.
Unsupported instructions or bounded formats restore the actual stored display,
with a diagnostic, instead of publishing a synthetic placeholder as success.
Only an actually unplaced PAGEREF target loses TargetPage qualification.
Unsupported formatting retains the known source family and physical placement,
alongside its stored display and diagnostic.
Dynamic header/footer PAGE and NUMPAGES saved caches remain retained across
page-only, layout-backed and combined updates, while rendering resolves each
physical placement independently.

Dynamic TOC entry materialization uses the section that owns the TOC field.
When the effective entry style has no right tab, the generated paragraph adds
one at page width minus the section's left and right margins. Missing,
nonpositive, or arithmetically invalid geometry uses the standard 9360 twip
text width. A style-owned right tab remains authoritative and receives no
direct duplicate. The entry of a heading numbered with a tab suffix also gets
a direct left stop after its number, as Word writes it: the first 240 twip
boundary at least 240 twips past the number, measured at 12 points, counting
240 twips of indent per level below the first. Numbering marker text and its
suffix are separate ordered run content. A tab suffix is `w:tab`, a space
suffix is preserved whitespace, and neither becomes a literal control
character inside `w:t`.

### Inline legacy Word pictures

A picture-only run across body paragraphs, table cells, headers and footers
paints an inline image for a qualified VML `<w:pict>` picture shape or OLE
`<w:object>` preview shape with positive width and height (`pt`, `in`, `cm`,
`mm` or `px`) and one internal image relationship (`r:id` or `o:relid`)
pointing to an `image/*` media entry. Benign Office picture attributes
(`o:spid`, `o:ole`, `o:spt`, `o:preferrelative`, `o:bordertopcolor`,
`o:borderleftcolor`, `o:borderbottomcolor`, `o:borderrightcolor`,
`o:allowincell`, `o:bwmode`, `stroked`, `filled`, `alt`,
`coordsize`, `fillcolor`, `strokecolor`, `w14:anchorId`), benign inline CSS
declarations (`visibility:visible`, `mso-wrap-style`, `mso-width-*`,
`mso-height-*`, `mso-wrap-distance-*`, non-absolute `margin-*` and
`mso-position-*`) and benign children (`<o:lock>`, `<w10:wrap type="inline"/>`,
`<v:stroke>`, `<v:fill>` without `opacity`, trailing `<o:OLEObject>` and
`<w:control>` inside `<w:object>`) are admitted while watermark shapes
(`rdocx-watermark`, `WordPictureWatermark*`, `PowerPlusWaterMarkObject*`,
explicit `rotation`, `opacity` or `<v:fill opacity>`) remain excluded.
Accepted and tracked layout use the story's image registry and the same
geometry as an inline DrawingML picture, including header top-margin pushdown
when a header image exceeds the nominal top margin. The run's original picture
or object XML stays verbatim in the document. Other shape directives and
unresolved or non-image references produce no inline picture.

### Word attachment previews

A supported Word attachment can carry a static VML image preview through a
relationship in the physical story part. Existing VML paint uses the
object's authored bounds. A passive link contributes metadata, and layout
does not resolve its target. A saved alternative-format part remains a
separate package payload until a consuming application imports it.

### Word DrawingML picture cropping

The picture painter works in local coordinates. It paints an authored
shape fill behind the image, applies the local crop clip, and transforms
the composed picture and clip together. A modeled line paints above the
image and a supported outer shadow applies to the resulting picture group.
An explicit no-fill or no-line does not add paint for that property.
Inline and anchored Word DrawingML pictures honor `pic:blipFill/a:srcRect`
(`l`, `t`, `r`, `b` in 1/100,000ths) whenever at least one edge is non-zero
and both visible fractions (`1 - l - r` and `1 - t - b`) are strictly
positive. Layout lowers a cropped picture to a clipped `GroupElement` whose
clip path is the picture's local extent `[0, 0, width, height]` and whose
child `PositionedElement::Image` expands to the full source rectangle
(`width / (1 - l - r)` by `height / (1 - t - b)` offset by `-expanded_width * l`
and `-expanded_height * t`). Inline cropped pictures emit `InlineItem::Group`
with `baseline: Some(height)` so both direct and `LineItem::Figure`-wrapped
pictures stand on the baseline (`baseline_y - height`) identically to uncropped
inline images, while `word_line_extent` classifies clipped single-image groups
as `WordLineExtent::Object` so proportional line spacing does not scale the
picture height. Anchored cropped pictures compose rotation
and opacity from `picture_effects()` on the same `GroupElement` so the clip
rotates with the picture. Negative crop insets stay finite inside the clip
box, and zero, absent or degenerate (`l + r >= 100_000` or `t + b >= 100_000`)
crops fall back cleanly to the uncropped image path without modifying source
XML.

### Word wrong-type paragraph style fallback and nested-table trailing cell marks

When `w:pStyle` references a style ID that is missing or does not have
`w:type="paragraph"` (for example a character style such as `FooterChar` or
`HeaderChar`), paragraph property and paragraph-level run property resolution
ignores the wrong-type style and falls back to the document's default
paragraph style (`Normal`), matching Word.

Inside a table cell, OOXML requires a trailing `<w:p>` even immediately after
a nested `<w:tbl>`. When that trailing paragraph after a nested table is
structurally empty (no visible line items, forced breaks, list markers,
anchored drawings, interactive form controls, field occurrences, visible
paragraph borders with positive width, shading or comment anchors), layout
suppresses its vertical height contribution to zero and omits any synthetic
paragraph-mark change bar while retaining its block and source identity, both
with and without `<w:hideMark/>`, except when the preceding nested `<w:tbl>` is
a zero-height floating table (`floating.is_some()` and `total_height() <= 0.01`),
whose trailing anchor paragraph retains one line height. All-`nil` or `none` `<w:pBdr>` declarations
carry zero painted width and do not block suppression. A cell ending in a structurally empty paragraph with `<w:hideMark/>` enabled
(read from preserved slot-12 `CT_TcPr.extra_xml` without altering raw XML) and
no change bar likewise suppresses its end-of-cell mark height regardless of
preceding paragraphs, while leading empty paragraphs, non-empty trailing
paragraphs, or visible borders retain their full height.

### Word picture-filled DrawingML shapes and leading-tab justification

A `wps:wsp` rectangle (`a:prstGeom prst="rect"`), rounded rectangle
(`prst="roundRect"`, drawn as a closed cubic-Bezier path using the OOXML
default `16667 / 100000` corner adjustment ratio for solid fills, `<a:ln>`
strokes, and clipped image fills), or ellipse (`prst="ellipse"`) with a direct
`wps:spPr/a:blipFill` relationship (`a:blip/@r:embed`, resolved by expanded
relationship namespace) renders its embedded image across the shape extent
behind any outline stroke and overlay text, for both anchored and inline
shapes. Shape `<a:solidFill>` and `<a:ln>/<a:solidFill>` resolve `<a:srgbClr>`,
`<a:sysClr>` (`lastClr` with standard system-color fallback), `<a:prstClr>`,
and `<a:schemeClr>` (including `tint`, `shade`, `lumMod`, and `lumOff`
modifiers against the document theme with standard Office scheme fallbacks),
and direct `<wps:style>` `<a:fillRef>` and `<a:lnRef>` references (`idx > 0`)
supply fallback fill, stroke color, and default stroke width whenever
`<wps:spPr>` does not declare an explicit fill, stroke, or `<a:noFill/>`.
Shape text boxes parse `<wps:bodyPr>` insets (`lIns`, `tIns`, `rIns`,
`bIns` with ECMA-376 defaults `91440`/`45720` EMUs when omitted), vertical
anchor alignment (`anchor="t"`, `"ctr"`, `"b"`), vertical text orientation
(`vert="vert"`, `"eaVert"`, `"mongolianVert"`, `"wordArtVert"` rotated 90
degrees clockwise and `"vert270"` rotated 90 degrees counter-clockwise with
transposed text measure and insets), and `<a:spAutoFit/>`. Shape fills also
parse `<wps:spPr>/<a:gradFill>` (`a:gsLst`/`a:gs`, `a:lin`, and `a:path`) and
paint linear or radial gradient shading on rectangles, rounded rectangles, and
ellipses when no solid or picture fill is present. Text
wraps to the shape width minus horizontal insets (or shape height minus
vertical insets when rotated), paints shifted by the
insets and vertical alignment, and resizes the shape's effective height (for
both visual painting and wrap-box geometry) to laid-out content height plus
vertical insets when `<a:spAutoFit/>` is active on horizontal text. When `a:blipFill/a:srcRect`
is present and valid, the picture fill uses the same clipped expanded-image
lowering as DrawingML pictures. Non-rect and unsupported presets do not paint
a rectangle picture fill or claim a picture draw owner, `a:blipFill` nested
inside `a:ln` or `a:extLst` is ignored, `CT_Anchor.embed_id` and
`CT_Inline.embed_id` remain picture-only, and raw shape XML stays preserved
verbatim.

Inline and anchored DrawingML grouped shapes (`<wpg:wgp>` under
`<a:graphic>/<a:graphicData>` with the WordprocessingGroup URI) render child
`<pic:pic>` pictures (including `a:srcRect` crops), child `<wps:wsp>` shapes
(solid fill, picture fill, outline stroke, straight lines and direct
`wps:txbx/w:txbxContent` text boxes) and nested `<wpg:grpSp>` child groups up
to depth 8. Each child maps from the group's child coordinate space (`a:chOff`,
`a:chExt`) into the group extent with child flip and rotation (`a:xfrm/@rot`,
`flipH`, `flipV`), inline groups classify as `WordLineExtent::Object`,
degenerate or non-positive extents stay unrendered, and raw group XML stays
preserved verbatim.

On compatibility-15 justified LTR Word lines, leading fixed left tabs (before
any text, alongside or without a leading list marker) with finite line reach
keep `WordSpaceFit` eligible so inter-word spaces after the leading tab
compress to fit a boundary word just as Word does. Mid-line tabs, non-left
tabs (`right`, `center`, `decimal`), unclamped past-margin tabs, non-justified
lines and the neutral `break_into_lines` entry point keep compression off. A
trailing default tab landing at the exact right margin stays on the current
line when no non-hanging content follows before a forced break or paragraph
end, while clamped explicit left stops and default tabs past the margin keep
wrapping. Underlined (excluding `w:u w:val="words"`), struck, and double-struck
`<w:tab/>` runs and field tabs paint their run decoration across the resolved
tab width. On justified lines containing tab stops (including list tabs),
neither tab items nor list markers count as inter-word gaps: extra space is
distributed only across spaces in text runs strictly after the last logical
tab when that tab is a left tab (keeping text before the tab anchored to its
tab stop and leaving text after right, center, or decimal tabs unstretched).

### Floating legacy Word pictures

A main-story body picture-only run with one qualified absolute VML
image projects to the existing floating picture layout path. The
supported text-relative horizontal and vertical bases use the column
and paragraph origins. Signed point offsets and positive dimensions
use the existing EMU conversion. A negative z-index places the image
behind text and a positive one places it in front. The image does
not wrap surrounding text. Resolve only the image relationship
owned by the body story. An optional VML shape definition must be a
minimal picture declaration or the qualified standard Word picture
definition. Unsupported directives or missing image bytes produce no
floating image. Keep the original run XML for
save and reopen. Table-cell inline pictures and header watermarks
retain their existing projection rules.

### Word watermarks

Header `w:pict` content has a conservative renderer-only projection. A direct
VML shape with finite positive point bounds becomes a text watermark when it
contains one VML text path string, or an image watermark when it contains one
relationship-namespaced image id alongside an explicit watermark indicator
(watermark shape `id` such as `rdocx-watermark`, `WordPictureWatermark*` or
`PowerPlusWaterMarkObject*`, explicit `rotation`, style or `<v:fill>`
`opacity`, or `position:absolute` without `<w10:wrap type="inline"/>`).
Ordinary inline header `<w:pict>` logos without those indicators stay in normal
header flow rather than being hijacked into centered page watermarks.
Namespace aliases and shadows are resolved by expanded name. Unsupported,
ambiguous, malformed, or unrelated VML remains preserved but does not enter
layout. Named VML colours and six-digit RGB values lower to shared colour.
Unsupported colours and unresolved image relationships suppress that watermark
and add a stable diagnostic.

Legacy horizontal rules retained as run-level `w:pict` children are a native
inspection classification only. They remain absent from Word layout and every
render backend, so classification does not create pixels or alter pagination.

Text watermarks shape with the deterministic font manager and image watermarks
reuse the scoped relationship entry in the layout's collision-safe
`MediaRegistry`. Both lower to an opacity-bearing `GroupElement` centered in the
section margin rectangle, with rotation around the local watermark centre.
Pagination inserts the selected group before behind-body drawings, ordinary
header content, and body elements. PDF and raster backends therefore use their
existing recursive group paths without watermark-specific code.

Header selection follows Word's variants rather than content emptiness. A
title page selects its first variant even when that variant is blank. When the
decoded `w:evenAndOddHeaders` setting is active, displayed even page numbers
select the even variant even when it is blank (either via a loaded even header
or footer part or via a synthetic empty-`rel_id` blank-even marker). When
`w:evenAndOddHeaders` is off and even parts are unloaded, orphaned
`type="even"` references leave displayed even pages on the default variant. `w:pgNumType/@w:start` resets
that displayed parity for a section. Missing later variants inherit only the
same type from the preceding section. No selected first or even variant borrows
default header, footer, or watermark content.

The native authoring facade preserves that selection contract. Creating a
first-page story enables the section title-page state. Creating an even-page
story does not change the document-wide even-page setting, which has its own
explicit getter and setter. Removing a variant authors an explicit empty story,
while inheriting it removes the direct reference. Cloned and replaced stories
retain their part-local images, links, drawings, fields, tables, and supported
nested content, so layout receives the same relationship-resolved content at
the geometry of the section that selects it.

Inline and anchored pictures in a selected header or footer resolve only
through that physical story's relationship scope. The scoped registry shares
the immutable image map without copying bytes, but exposes only keys prefixed
by the selected main-part relationship. A missing, external, or wrong-owner
image relationship produces one stable diagnostic and the empty-media
sentinel. It never falls back to a body image with an equal local identifier.
The complete relationship identity and resolved part bytes remain part of the
header and footer cache key.

Comparison-only namespace closure does not change layout relationship scope or
drawing geometry. Accepted and rejected packages retain body, header, and
footer image ownership, so layout receives the same relationship-resolved
drawing after namespace declaration placement is normalized for comparison.

Every public document mutation and mutable-accessor entry point clears both
completed result caches before changing or exposing content. It preserves the
normal engine so safe paragraph and shaping work can be reused after an edit.
Rendering every page through the single-page entry point therefore performs one
layout per font mode instead of one layout per page. The presentation facade
follows the same ownership model when it is added.

```rust
pub fn layout_presentation(input: &RenderInput) -> Result<LayoutResult>;
pub fn layout_presentation_deterministic(input: &RenderInput) -> Result<LayoutResult>;
pub fn layout_slide(input: &RenderInput, index: usize) -> Result<PageFrame>;
```

Both whole-presentation entry points use the same private page-lowering path.
The normal entry point retains system-font discovery. The deterministic entry
point starts from `FontManager::new_deterministic()`, then adds only explicit
font files already present in `RenderInput` before lowering every slide.

The `rpptx` facade assembles a presentation package into this input through its
deterministic render boundary. It rejects a source-to-resolved shape-count
difference and verifies that page count matches slide count before returning.
Tables with a known built-in PowerPoint style ID receive the resolved family
and theme accent even when `ppt/tableStyles.xml` omits the definition. The
renderer consumes those resolved fills, text colours, and borders through the
same deterministic page path as package-defined styles.
The CLI thumbnail path uses this same boundary for slide one. It derives DPI
from the rendered page width so the PNG is exactly 320 pixels wide while its
height remains proportional, then applies the normal per-slide pixel bound.
The corpus driver in `crates/rpptx/examples/render_deck.rs` calls that boundary
for all 50 pinned decks, renders every page at 150 dpi, and writes one TSV row
per slide. Each row records the positive-extent source leaf count, resolved
shape count, dropped count, diagnostics, and PNG path. A panic or missing page
fails the driver.

ODP interchange does not add a rendering path. Imported content enters the
existing presentation model, and exported content leaves from that model.
LibreOffice is used only as the pinned two-direction structural and PDF record
oracle. Existing deterministic presentation rendering and the 49-entry hash
harness remain unchanged.

HTML presentation import also adds no rendering path. Supported boxes become
ordinary shapes, text boxes, tables, pictures, and hyperlink relationships
before save and reopen. Explicit CSS pixels use 9,525 EMU and the imported deck
uses a 1,280 by 720 CSS-pixel slide. Deterministic rendering therefore consumes
the same PresentationML model as authored slides. The browser differential
uses the bundled Carlito bytes, 96 DPI, at most one CSS pixel of geometry
error, exact reopened structure and text facts, and a full-image luminance SSIM
floor of 0.95.

PDF presentation import also adds no rendering path. The private interpreter
lowers supported PDF graphics state, paths, text, raster images, and links into
`PageFrame` and `PositionedElement` values. Preserved mode rasterizes that page
through `oxml_pdf::render_page_to_png` before normal picture insertion.
Editable mode projects the same normalized geometry into ordinary slide
content. The shared PDF dash state accepts strictly positive arrays whose phase
is zero or lands on an exactly representable dash boundary. Zero members,
interior phases, and positive members that would become zero DrawingML stops
diagnose and omit affected strokes until a valid dash state or graphics-state
restore. The differential oracle is Poppler 26.01.0 at 150 DPI with exact page
dimensions and a raw full-image luminance SSIM floor of 0.995. Pixel-aligned
representative geometry includes a 38.4-point styled square so renderer-only
antialiasing does not weaken the metric while stroke, text, and image content
remain painted. Deterministic embedded Carlito bytes and
explicit geometry, image, text, link, and fill perturbation checks make that
boundary reproducible.

The additive timeline path resolves the same slide into a
`ResolvedTimelineSlide`, which pairs each resolved shape with its stable source
identity and carries the evaluated frame state. Evaluation accepts only finite
public state. It applies supported entrance, exit, emphasis, and motion values
in slide or target geometry as required by the source token. Group-target
transforms and clips use one group coordinate space, including nested groups.
Container endpoints constrain child state, and invalid targets, arithmetic,
directions, or unsupported modes add diagnostics rather than executable
fallbacks.

`rpptx-render` lowers evaluated shapes through the same private page path used
by static rendering. Cut, fade, wipe, push, split, cover, uncover and zoom compose complete
`PageFrame` groups without changing backend contracts. Fade uses source-over
composition with the opaque outgoing page. Directional wipes clip in the
oriented transition space. Morph correlates explicit `!!` names across stable
source identities, interpolates compatible geometry and extents, and
crossfades unmatched content with diagnostics. The outgoing morph page and its
evaluated state always use the same timestamp. Static entry points retain their
original non-identity resolver and byte output.

The media-aware timeline entry point shares this one assembly and returns the
ordinary deterministic timeline frame with ordered `EvaluatedMediaState`
values. Playback folding is source ordered and checked. It covers play, pause,
stop, seek, click and automatic triggers, trim bounds, normalized volume, and
finite looping. Non-looping playback becomes stopped at the exact finite end.
Looping without a known positive interval stays diagnostic.

A valid audio or video poster lowers through the existing image path. Explicit
fallback policy can retain that poster, replace it with a deterministic
`Audio` or `Video` group shaped with bundled fonts, or fail closed. Only poster
PNG or JPEG bytes enter `RenderInput.media`. Audio and video payload bytes do
not enter renderer media, and no page, PDF, or raster backend decodes a media
codec. The existing static and timeline entry points retain their exact page
and diagnostic behavior.

The deterministic animation path accepts explicit slide segments with positive
durations, fixed click counts, and optional outgoing slide indices. A segment
produces `ceil(duration_ms * frame_rate / 1000)` samples. Sample `n` uses
`floor(n * 1000 / frame_rate)` as its slide-local timestamp, so it never crosses
the declared segment duration. Output timestamps add the checked preceding
segment durations. Frame rate, dimensions, per-frame pixels, frame count, total
sampled pixels, estimated output, slide indices, JPEG quality, and all
arithmetic are validated before the affected render or allocation boundary.

One deterministic package, resolver, font, chart, picture, and media assembly
is retained for the complete export. Each sample evaluates and lowers on demand
through the media-aware timeline path. Its ordered timing, media, package, and
composition diagnostics are appended before the frame is released. At most one
resolved frame is retained. The page is rasterized at the exact requested pixel
dimensions and composited to opaque RGBA over its page background before the
next stage.

Animated GIF receives that opaque frame directly. Its cumulative integer
centisecond distribution prevents long-run duration drift, and its loop field
distinguishes one play, infinite playback, and an explicit positive total play
count. Motion JPEG AVI encodes the opaque RGB frame directly into one capped,
seekable RIFF buffer. The writer patches header sizes in place, retains only one
bounded 16-byte index record per frame, and appends `idx1` after `movi`. Every
codec write is capped before growth. Neither format invokes a subprocess or a
system codec.

## Word TOC entry ink

A generated TOC entry carries the Hyperlink character style on its run, and Word
paints that entry in the TOC paragraph style's ink rather than the Hyperlink
character style. The layout engine recognizes a paragraph style whose identifier
has an ASCII case-insensitive `toc` prefix whose remaining trimmed text parses
as a numeric level from 1 to 9, or whose trimmed name equals `toc N` for
N from 1 to 9 under ASCII case folding, and omits a Hyperlink
character style from that entry's run resolution. Both a Word-written TOC and an
rdocx-built TOC therefore paint `#000000` without underline. The same Hyperlink
run in an ordinary body paragraph keeps its colour and underline. Source XML and
stored field instructions are unchanged.

## Numbering-aware heading placement

Heading level follows the shared effective paragraph cascade, including table
styles and direct outline suppression. Number suppression does not erase an
otherwise eligible heading. Physical accepted order supplies numbering, while
actual positioned source spans supply navigation pages. Repeated table-header
painting contributes one navigation source. Unplaced headings have no invented
page. Existing direct-paragraph outline destinations retain their coordinates.

The facade's qualified generated-result exclusions suppress cache-only heading
and copied SEQ sources, retaining genuine accepted runs before and after partial
paragraph caches. Valid visible numPr list advancement retains its established
provider behavior. Only exact current-input facts survive fresh sequence
snapshot regeneration. Lower detached layout inputs without those facade facts
do not infer generated-range ownership. Header/footer STYLEREF rendering selects
from actual page placements, independently from one shared part's saved cache.
Style aliases and physical page candidates are indexed once per operation for
both paragraph styles (`<w:pStyle>`) and character styles (`<w:rStyle>`),
grouping contiguous non-vanished runs (including non-generated cached field
runs) that share a character style while respecting the active revision view,
omitting table-deleted paragraphs, and honoring generated-field
`navigation_exclusions`. Layout-time header/footer and body `STYLEREF` replacement and facade
`Document::evaluate_fields` (via `WordLayoutResult` character-style spans,
excluding `omitted_by_table` cells) both resolve paragraph and character
styles while preserving `\l`, `\n`/`\r`/`\w`, and `\p` semantics.
The paginator retains alignment metadata for physical fields across right,
center, and decimal tab stops, as well as non-tab-aligned right, center, and
left lines (and pre-first-tab or post-left-tab segments on left-aligned lines)
so dynamic field substitution realigns line positions and closes inter-run gaps
without moving vertical or full-width borders. Only qualified
STYLEREF replacements consume that metadata through existing tab realignment.
Unsupported fields are not reinterpreted. Rich multilingual runs retain the
existing limitation that they carry no tab-alignment metadata.

Unplaced eligible headings are limited to sources admitted by the existing
shared effective-paragraph provider. Raw storage in vertical-merge continuation
cells remains outside that provider, as in established table layout. No skipped
cell traversal or counter is added. An actually unplaced admitted source has no
invented page, and unsupported STYLEREF source selection retains its cache.

Direct resolved numbering-level `marker_rpr.vanish=true` suppresses marker ink
and the outline's visible marker only. The numbering counter, suffix layout,
accepted heading and counter-derived REF/STYLEREF values remain independent.
No paragraph-mark or ordinary-text hidden property is inferred as marker
formatting. The captured Word 16.114 hidden-marker result matches those
counters. REF returns 1 and STYLEREF returns 2.

Chinese counting uses positional ideographs above 99 and uses U+25CB for
zero. Chinese counting thousand uses decimal place units and U+3007 for zero
and internal gaps. It suppresses the numeral above 999,999. The list template
still emits any surviving literals, and the counter advances. The shared
formatter supplies list markers, numbered heading and reference labels, and
automatic footnote and endnote labels. Legal list numbering and custom note
marks keep their existing overrides. The source numbering format is preserved.

REF and STYLEREF `\w` keep each level's literal level text. A level whose
text already contains every ancestor placeholder replaces the accumulated
path. Any other formatted level is appended, and one trailing full stop is
removed. `\w` with `\t` keeps the literal-free full context. An unnumbered
STYLEREF caller has no list context, so `\r` returns the current level, the
same result as `\n`. The existing resolved-number formatter owns this default
for both field evaluation/cache updates and positioned rendering. Callers pass
their actual numbering rather than selecting a second fallback policy.
REF `\r` with no caller numbering keeps the full
context. `\r` shares context across concrete instances of one abstract
definition when neither instance has a start override. A different
definition, or any instance start override, keeps the full context. The
same concrete instance still omits only its shared prefix.

An ambiguous generated-owner scan becomes a private stamped failure fact on
WordSequenceSnapshot through the narrow doc-hidden
`set_navigation_failure(&mut self, &LayoutInput, String) -> Result<()>` bridge.
Fresh sequence regeneration preserves only the exact-current-document and
physical-part-qualified failure. Ordinary rendering keeps existing stored cache
paint and counter behavior and reports an existing layout Diagnostic. The new
numbered outline refuses through `WordLayoutResult::navigation_failure() ->
Option<&str>`, and newly supported STYLEREF retains cache with an ordered
diagnostic. Explicit ambiguous rebuilds retain their existing atomic refusal.
This is not an empty successful source discovery or a new ordinary REF/SEQ
policy. Snapshot equality includes the private status and invalidates caches.

TOC selectors reuse source-qualified navigation facts from actual layout.
Every registered paragraph under a table decision retains its physical source
path, including nested tables and valid controls. Actual accepted row/table
removal and continuation-cell omission record unplaced facts with no heading
level or style. Table cache hits replay the returned placement decision against
fresh source paths. Ordinary and nested placed headings keep the existing
effective-paragraph provider and page placement.

The doc-hidden native `paragraph_omitted_by_table(SourceNodeId)` query returns
Some(true) for actual table omissions, Some(false) for other qualified
navigation, and None for missing or unknown qualification. TOC discovery checks
this result before every style, outline and explicit selector. Missing facts
remain subject to existing freshness/refusal rules. STYLEREF and numbered
outline consume the same cleared eligibility, without invented pages or a
second cascade. Explicit custom-style assignments remain independent among
admitted sources. An explicit heading range also bounds outline-derived
fallback, and outline-only selection keeps all admitted levels. Snapshot source
stamps and atomic rebuild requirements remain unchanged.

## Word bookmark field pagination

INDEX, caption-selected TOC and TOA rebuilding creates provisional entries
before obtaining one immutable deterministic `WordLayoutResult`. Every page
and range endpoint is read through `bookmark_page_section` from that result.
The transaction never measures source pages before table insertion and never
runs a second paginator. A range uses both checked bookmark endpoints, including
the sequence context at each endpoint for chapter-prefixed INDEX entries.
Caption selection uses TOC `c` or `a`, independently of its `s` page prefix.

Generated INDEX, caption-selected TOC and TOA page labels use the same target
section formatter. Their physical range ordering and sequence prefixes remain
separate from the formatted label. Section-format facts are prepared once for
each operation rather than serializing the section for every entry.

INDEX hierarchy, repeated-page suppression, cross-reference punctuation,
run-in entries, page emphasis and chapter separators follow the pinned en-US
captures. Sorting is bounded to ASCII keys with case-sensitive grouping and
captured lowercase-first ties. Other sort keys retain the generated owner.
Caption entries preserve rich source runs and use real caption SEQ decisions,
while styled TOC selection follows its explicit style set. Authority occurrences
join by category-local short citation and display the first long citation.
Passim applies at the captured five-distinct-page threshold. TOA `h` emits
category headings, not hyperlinks. Category headings follow the sixteen
captured default en-US labels, with categories 8 through 16 displayed numerically.

Word `REF` fields resolve the text of one uniquely correlated typed main-story
bookmark before shaping. Paragraph correlation follows document order through
body paragraphs, laid-out tables, and modeled content controls. A missing or
ambiguous target keeps the stored field display and emits a stable diagnostic.
`PAGEREF` follows the same validation, then shapes the fixed page placeholder
and carries a format-neutral target id through line breaking. Direct and
accepted wrapper-local bookmark markers use the same projected run boundaries
as accepted hyperlink, revision, and inline-control text. Opaque wrapper
markers do not enter the target model. Tracked layout uses the corresponding
tracked boundary, including deleted and moved-from runs before an accepted
marker. Complex-field collapse and in-memory direct-run mutation preserve both
coordinates. When two markers share one projected boundary, encounter order
qualifies their direction before layout creates a bookmark target.

A page field placeholder in text after a right, centre or decimal tab stop
records where that text lies on its line. Once pagination gives the field its
value, the text closes up around it and moves back by the share its stop
aligns on, as far as the tab allows, so it stays on its stop as in Word.

Only bookmarks named by a valid `PAGEREF` add a zero-width target marker to
page output. After the document paginates once, the existing field substitution
pass records the page containing each target, reshapes PAGE, NUMPAGES, and
target-page values, and removes the target markers. It does not run pagination
again. Main-story layout visits valid block content controls at body, table,
row, and cell level in the same paragraph order used by bookmark and TOC
discovery. Body and cell controls admit paragraphs and tables, table controls
admit rows, and row controls admit cells. Other Word child shapes stay opaque
to parsing, bookmark and TOC discovery, and layout. A field inside any of those
laid-out paragraphs follows the same target discovery and substitution path.
If a valid PAGEREF target does not
reach pagination, layout emits a stable diagnostic and removes its
`TargetPage` classification so the fixed placeholder cannot be consumed as a
resolved value. Normal and deterministic layouts use this identical algorithm,
with the deterministic entry point restricted to bundled and
document-supplied fonts.

The native facade exposes a separate read-only field evaluator for automation
callers. `PAGE` and `NUMPAGES` always report pagination deferral. A valid
`PAGEREF` also reports deferral, while a missing or ambiguous target keeps its
stored display with a stable diagnostic. The evaluator does not replace the
single post-pagination substitution pass. SEQ evaluation is font independent
and uses the same accepted physical source snapshot as rendering. Numbered REF
may consult deterministic layout's existing resolved-numbering context. REF
resolves unique bookmark text and numbering with the same shared formatter as
layout. Numeric pictures precede character and general formatting. Missing,
ambiguous, locked or unqualified sources retain stored display with diagnostics.

SEQ instruction descendants place zero-width counter events before their owning
visible cache. Generated cache fields place no events. Shared furniture repeats
are single structural placeholders resolved from each actual page boundary.
With no preceding value, the exact stored text is retained without formatting
it again. Related notes retain their source-bound resolved value. Hidden results
have no glyphs or advances and preserve counter placement independently.

Selected header and footer text-box anchors paint through the existing shape
renderer. Paragraph-relative coordinates use content-relative story y once.
Behind-document furniture follows background layers and precedes all text.
Front furniture follows story text and precedes front page borders. Existing
page, margin, column and character coordinate policies remain unchanged.

REF typed note caches participate in existing note layout after reopen. Comment
references remain nonpainting, while copied literal cache text paints normally.
Measured related-story and selected text-box REF-f contexts retain literal text
without creating new note owners. Unselected fallback XML stays untouched.

Layout attaches `FieldSource` to PAGE, NUMPAGES, SECTION, SECTIONPAGES and
PAGEREF display runs. It names the source paragraph node and the field's preorder
index through nested instructions and cached results. Ordered cached segments
retain the exact nested field owner and its direct formatting. Effective locks
include every cached ancestor, so a locked intermediate owner prevents live
substitution of otherwise unlocked descendants. A visible cached
child receives its own physical placement across page and column breaks. An
invisible child remains unplaced. Instruction operands alone inherit their owning
display's placement. Rebinding preserves this identity through rich tables,
controls, notes and selected typed text boxes, independently of `SourceSpan`.

`WordLayoutResult` retains immutable page-section records, field placements and
bookmark target ownership from the same pagination pass. Several continuous
sections may occupy one physical page. Furniture and displayed numbering use the
first owner on a shared page and the active later section on subsequent pages.
A restart in a later section consumes its shared first page before advancing its
own sequence. The section inventory includes control-owned ending paragraphs
and excludes section properties inside table cells. Active furniture relationship
selection and inherited references follow that same main-story section order,
including nested block controls.

Fresh Word 16.113.2 build 16.113.26092012 captures pin saved cache policy. Literal
header and footer PAGE and NUMPAGES caches stay unchanged for simple and complex
forms and all furniture variants, including singly placed stories. Rendering
still substitutes dynamic per-page values. SECTION and SECTIONPAGES use measured
owner placement. Unique target-owned PAGEREF may update an unused source story.
PAGE uses its source section's numbering and PAGEREF uses its target section's
numbering. NUMPAGES, SECTION and SECTIONPAGES have decimal base values. Numeric
picture switches operate on raw numbers before section display formatting.
Unsupported formats, missing or ambiguous ownership and locks preserve caches.

Note field physical placement records where text is painted. Its PAGE and SECTION
values follow the unique body note reference, including document-end notes printed
on another page. Rich note tables retain real row geometry and cell sources across
continuations. Section-end notes consume the final continuous member's boundary
and document-end notes resume after the consumed flow band.
Generated note labels keep exact text source None. An independent structural
note_reference_source channel retains the reference owner through shaping,
painting and source rebinding. Default and explicit document-end notes preserve
bounded restart reuse, including unused parts, middle-tail reuse and final-body
completion with fitting or overflowing note content.


Continuous footnote flow projects typed compatibility settings. Authenticated
mode 12 and default-mode captures advance at a continuous boundary after an actual
placed footnote. Mode 15 captures retain continuous flow on the same page. With
`footnoteLayoutLikeWW8` true in legacy mode, following paragraphs remain until the
next actual footnote-bearing block or page extent. Orphan definitions and endnote
references do not trigger that branch. The bounded Word immediate and relocated
anchor pairs support the [documented legacy footnote rule](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/8a382070-ad9b-4723-98f9-49f0277f56cd).

REF switch evaluation uses the bookmarked paragraph's resolved numbering in
the flattened main-story paragraph order, including paragraphs inside tables
and those after a table. `\n` returns the target level and `\w` returns its full
numbering context. Word 16.112.3 measurements show that `\r` returns the target
level when source and target share the immediate numbering parent. For a
target level expression that does not embed ancestor placeholders, a different
parent produces the full target context. `\t` removes literal alphanumeric and
whitespace level text while retaining source punctuation. `\p` appends `above`
or `below` for main-story targets, including an unnumbered target, and never
borrows a main-story numbering context for another story. Layout records
resolved numbering and all bookmark starts against source paragraphs. A first
pass builds the complete result-local reference index whenever visible REF
projection is required, then a second pass resolves both forward and backward
targets. Facade numbering layout is created lazily only when a REF or TOC
consumer requires it.

Native TOC insertion writes a dynamic field around its generated entry cache.
The inserted field therefore uses the same rebuild and pagination path as a
producer-authored dynamic TOC after headings change. The generated right tab
uses the section text width, falling back to the Letter default when the width
is absent, non-positive, or outside the supported twip range.
Explicit rebuild can convert a positively admitted adjacent main-body
heading-simple owner to an empty balanced complex envelope before this same
pipeline. Its explicit heading range and optional h/z switches use the existing
field evaluator. The conversion is not an ordinary save, field-update or layout
normalization, and does not admit INDEX, TOA or other simple selectors. Heading
discovery, accepted source/omission rules, bookmark allocation, entry styles,
section geometry, deterministic bundled-font pagination and placed PAGEREF
substitution remain the existing authorities. Conversion never predicts a
bookmark, page or formatted label, changes nominal fonts or relaxes geometry.
A missing entry style is appended to the original styles bytes when the shared
append predicate holds. Its final read must equal the generated successor, so
style resolution, fonts and layout receive the same model inputs.

When field boundaries occupy TOC entries, rebuild places begin and separator
in the first generated entry and end in the last, without adding blank entry
paragraphs. One entry owns both boundaries. Zero entries retain balanced
markers without obsolete entry styles and permit a later positive rebuild.
Distinct marker-only boundary paragraphs retain their existing layout policy.
Table-of-contents rebuild creates its provisional PAGEREF fields before
calling the deterministic bundled-font layout. The existing post-pagination
pass remains the only page-target authority. Rebuild reads those displayed
target values, materializes them into the owned TOC cache, reopens the final
package, and discards the completed provisional layout. It does not estimate
page numbers or run a second pagination algorithm. It qualifies the target's physical page through `bookmark_page_section` and
checks the actual source instruction and shared formatted target label. Roman,
letter and restarted labels are text, not physical page indices. Missing,
stale, unsupported, inconsistent or unresolved targets refuse atomically. The Word layout result owns
the result-local target-to-bookmark mapping. Facade substitution therefore
uses the same accepted-revision projection and positioned table, row, cell,
and content-control order as bookmark markers and PAGEREF layout. A revision
inside a hyperlink uses the hyperlink owner's raw paragraph position for this
ordering, including a hyperlink whose only modeled content is revised. Heading
sources on a TOC boundary paragraph concatenate only accepted runs outside the
owned old-result range, so the displayed title and generated bookmark cover
the same post-end content.

## Shared chart legend geometry

Word and Presentation chart groups consume the same measured legend layout.
Right, left, top, bottom and top-right positions reserve exterior plot space
when overlay is false. Overlay true retains the full plot and intentionally
allows overlap. Hidden or absent legends reserve no space. Shaped advances,
font-relative keys and row spacing determine the bounds before marks and axes
are laid out. Horizontal legends wrap within chart width. The renderer refuses
unbounded or insufficient layouts rather than painting labels outside the
chart. All backends consume the resulting group without separate legend logic.

## Shared picture decoding

PNG decoding supports all existing 8-bit channel forms with plain or Adam7
interlace. Each pass has its own filter rows and scatters into the full raster
before channel separation. Plain and interlaced flat-colour inputs retain the
same rendered page pixels.

EMF probe dimensions use positive inclusive pixel bounds. Invalid bounds fall
back to positive frame differences converted by integer multiplication by 96
and division by 2540, without adding one to frame dimensions. WMF probing
supports Aldus Placeable headers (converting the bounding box using its
units-per-inch field at 96 DPI) and standard WMF headers (scanning bounded
records for `META_SETWINDOWEXT`). Gzipped EMZ and WMZ payloads inflate under a
16 MiB cap before sniffing. The raster player uses integer
`(1024 / longest).clamp(1, 8)` upscaling up to 1024 px, 1:1 up to 64 MiB RGBA,
and proportional downscaling into 2048 px for valid high-DPI printer-DC
metafiles up to 65,536 px per axis, rejecting dimensions above 65,536 px or
checked RGBA products above 64 MiB before allocation.

The EMF and WMF raster player covers window and viewport mapping, map modes and
world transforms, save and restore DC, stock and created solid and dashed pens
(`PS_DASH`, `PS_DOT`, `PS_DASHDOT`, `PS_DASHDOTDOT` and `PS_USERSTYLE` custom
dashes), solid and translucent-tint hatched brushes, 16-bit and 32-bit
polylines, polygons, Beziers and `POLYDRAW`, rectangles, rounded rectangles,
ellipses, arcs, chords and pies, path brackets, region fills/frames and
clipping paths and regions (`EMR_SELECTCLIPPATH`, `EMR_EXTSELECTCLIPRGN`,
`EMR_INTERSECTCLIPRECT`, `EMR_EXCLUDECLIPRECT` with all five `RGN_*` modes,
bounded `RGNDATA` rectangle counts, bounded `SAVEDC` stack depth and
`RESTOREDC` mask restoration across vector fills, strokes and blits),
`STRETCHDIBITS`, `BITBLT`, `STRETCHBLT`, `ALPHABLEND` and horizontal/vertical
`GRADIENTFILL` with 1, 4, 8, 16, 24 or 32-bit uncompressed, `BI_RLE8`,
`BI_RLE4`, `BI_BITFIELDS`, `BI_JPEG` or `BI_PNG` DIBs, and `EXTTEXTOUT`/`TEXTOUT`
text outline rasterization using caller-supplied layout fonts (plus `ETO_OPAQUE`
fills). DIB sampling retains source crop and signs, mapped affine destination
and alpha or ternary ROP composition. A source-free ROP does not require a
fictitious DIB or source clip. A pattern-dependent ROP needs a solid brush. NOP
preserves complete RGBA and does not mark an otherwise empty image as drawn.
Unsupported palette-object dependencies do not set the drawn flag. When GDI EMF
records draw nothing, collected `EMR_COMMENT` `EMF+` chunks are replayed by the
EMF+ fallback player, which sets the drawn flag when an EMF+ record paints. No
painted supported record means unsupported format. This is a raster
subset, not vector output or exact GDI parity. Continuous mapping, affine
stroke width, pixel-centre crop sampling and edge coverage are approximations.

New Word shapes, text boxes, groups and connectors use the same qualified
layout projections as imported drawings. A group preserves child order
and scales its child coordinate frame. The root wrapper controls inline
or anchored placement and outer extent. The root DrawingML offset is
retained, and nested DrawingML offsets place their groups within their
parent frame. Child flips and rotation precede the parent scale on each
axis, including on imported groups with unequal parent scales. A connector
retains its declared line or bent preset. An attached
end uses the preset site evaluated at the cumulative displayed aspect
ratio, then mapped back to child coordinates for the sibling's flips and
rotation. A free end keeps its point from the submitted connector
transform. A grouped straight connector can span one collapsed axis. A
point connector is refused. The bent preset path evaluator requires positive
width and height. Text boxes
project their own rich paragraph story under the drawing owner.

The ordinary Word picture projection renders the PNG preview of a paired
SVG drawing. Office and LibreOffice can select the SVG extension.
The compatibility rectangle and text box project into the same checked
frame as the modern shape within the supported placement and paint subset.
An explicit text watermark pair uses the Word textpath type to retain
visible glyphs at the supported opacity. Image fallback opacity is encoded
in the PNG alpha samples so that legacy renderers can paint it without
relying on a VML fill opacity for imagedata. Default drawing and imported
rendering paths retain their earlier selection.

Word picture diagnostics use actual inline, anchor and resolved VML emission
owners. `WordLayoutResult::picture_draw_owners` retains image relationship and
optional related-story relationship ids. Media hashes and unused image-map
entries do not supply owners. Scoped lookup never falls back to a main-story
relationship. Fresh layout transactions replace capture state, and the VML
header/footer cache replays its charged owner snapshot. Ordinary paragraph and
table cache predicates exclude drawing content. All fresh facade publishers,
including the alias-aware caller-font route, annotate before caching or returning
the owned bundle. Unsupported and undecodable sentences retain relationship and
story identity and appear once in diagnostics before encoding. Missing VML
parts keep their existing unresolved sentence.

### Output-neutral decoded image reuse

The PDF writer reuses a successful decode through its exact image identity,
described under "One XObject per exact image identity" above, and keeps no
separate decode memo. That identity uses the same MIME, decoder route and
immutable bytes a decode memo would key on, and it publishes every successful
decode, so a memo could never hit. Every occurrence keeps its own `/Im` name and
paint and maps to its identity's one XObject and optional soft mask. Failures
are decoded again at each occurrence and never stored. With the optional
`parallel` window on, both members of a window pair still decode, and the
serial walk, the creation-failure fallback and the last unpaired occurrence
look the identity up before decoding.

The rasteriser keeps one recent successful prepared pixmap per public raster
operation. Pages on the calling thread share that operation memo. A worker
page of a spawned pair uses a fresh memo that drops with its job, so no mutable
memo crosses workers. Every occurrence keeps its own transform, clip, mask,
opacity and bilinear paint. One PowerPoint slide lowering converts each
selected media slot to a shared payload once, after that occurrence's own
crop, geometry and tile budget checks. PDF object deduplication and the PNG
predictor stream are the output changes described above.

Retained restart pages charge each image occurrence the pinned `Arc<[u8]>`
allocation request for its length, 16 counter bytes padded to alignment 8 on
the qualified target, instead of a Vec capacity. Aliased occurrences are
charged per occurrence. Overflow declines the cache.

## Chart numeric labels

Numeric label pictures support zero and optional digits, decimal rounding,
variable-width grouping, scaling commas, percent, quoted and escaped literals,
currency brackets with stripped locale suffix, the eight named colour brackets,
underscore and star. Up to four sections use positive, negative, zero and ignored
text-section selection. Exact whole-code `General` remains supported. Date/time,
scientific, fractional, conditional, text-only, empty and more-than-four-section
codes refuse projection. Finite refused codes draw using Rust Display General
values and one fallback diagnostic. Non-finite failures still propagate.

`unsupported_number_formats` deduplicates first occurrences in physical plot
order: label codes, numeric categories, point overrides, then axes. Painter
fallback covers numeric categories, value labels and percent labels. Word and
presentation add fallback diagnostics only after the chart group paints.
Imported format spellings are not rewritten.

## Word chart pagination

The Word layout input owns parsed chart targets scoped to the relationship
source, the effective DrawingML theme, and the standard DrawingML colour map.
Header, footer and note layout carry the related part scope through table and
text-box layout. A local relationship ID can denote different charts in two
stories. The paragraph engine
renders a chart into a local `Group` with the same `FontManager` used for the
surrounding document. `InlineItem::Group` and `LineItem::Group` carry the
result through shared line breaking with the same width, height, ascent, and
descent rules as an image. Pagination translates the local group to the
resolved line position without changing its children. Checked measurement of
footnote and endnote items uses the same chart owner and retains existing
note image and grid measurement behavior.

For a single Cartesian Word chart, a qualified positive finite
`majorUnit` on a linear value axis with explicit ordered bounds spaces
gridlines, marks and labels at intervals from the minimum, up to the
maximum. The original domain still positions and clips plot data.
Malformed, ambiguous or unrepresentable intervals use the existing
scale policy, as do automatic and logarithmic axes. PowerPoint keeps its
established chart scale policy. Rendering leaves the source chart part intact.

A qualifying clustered-column Word chart uses a measured plot frame
for a single series and visible bottom category and left value axes.
The value scale is explicit and zero-based, with whole-number ticks
through the declared upper bound. The plot insets use the shaped Carlito tick and category labels and their
line metrics. Marks, clipping, gridlines and axis annotations share
that plot frame. The default rectangular chart background and outline
apply to this qualified route when the chart-space appearance is
omitted. The shared renderer serves other chart layouts and slides.
Retained manual layout, unsupported axis controls, and unmodeled text
formatting use the established projection. The measured frame admits
ordinary chart-space metadata from the verified native controls. Explicit
style, color-map overrides, alternate content, and opaque ChartSpace or
Chart controls retain the established projection.

An informative inline image or chart uses the additive `Figure` variant in
the same non-exhaustive inline and line enums. The variant carries alternate
text and the logical figure id around an unchanged `Image` or `Group`, then
pagination lowers it to `PositionedElement::MarkedContent`. Existing `Image`
fields and direct constructors remain unchanged. Existing drawing and chart
group constructors use `baseline: None`. A drawing with no usable alternate
text stays on the existing variant and becomes an artifact.

An anchored chart uses `AnchoredContent::Group`. The existing anchored drawing
path resolves its page rectangle, wrapping distances, and behind-text order,
then translates the local group to that rectangle. Missing, external, or
malformed chart targets and chart-renderer errors produce a visible placeholder
group plus a stable layout diagnostic. They do not disappear and do not move
chart logic into a PDF or raster backend.

## Word OfficeMath layout

`rdocx-layout::LayoutInput` carries optional document-wide `MathProperties`
from the relationship-resolved settings part. The paragraph projection inserts
typed inline and display equations at their retained raw boundaries. Inline
equations participate in ordinary line breaking. Display equations introduce
line boundaries before and after non-terminal equations (omitting any trailing
synthetic line break when `<m:oMathPara>` is the final item in its paragraph),
default `preSp` to `0.0 pt` when `<m:mathPr>` omits `<m:preSp>`, and apply
their typed justification, margins, and spacing inside the available paragraph
width.

The private Word math module recursively measures runs, fractions, scripts,
pre-scripts, radicals, matrices, upper and lower limits, n-ary operators,
delimiters, and accents with the same `FontManager` used by surrounding text,
measuring math text runs through `word_line_metrics` so `OS/2`
`USE_TYPO_METRICS` math faces such as Cambria Math keep typographic ascent and
descent.
The approved deterministic fallback is bundled Caladea. Supported constructs
lower only to shared text, line, path, and group primitives. Visible unsupported
content emits one stable source-path diagnostic, while the untouched typed tree
continues to own its retained XML.

Fonts with an OpenType MATH table supply the actual math axis, fraction rule
and independent numerator/denominator clearances, script shifts and sizes,
italic corrections, radical gaps and prepared vertical glyph variants. Private
font reads honor the selected face index. Display frames measure actual glyph
ink with MathLeading and retain RadicalExtraAscender above radical ink. Their
leading adjustment never moves a run-only display above its ordinary font frame.
Mixed and structural equations retain their actual-ink adjustment and existing
upper bound.
Integral side limits attach independently rather than accumulating widths. Covered finite Greek mathematical italics retain logical codepoints while
using the selected MATH face's glyphs. Covered mapped Latin and Greek ordinary
math atoms use actual italic advance corrections before operators, explicit math
spaces and run ends. Multi-character identifiers gain no inter-letter spacing,
upright and normal text gain no math corrections, and pi retains its historical
handling. Script attachment consumes an already-applied terminal advance
before its own superscript or subscript rule, so a physical correction is counted
once. Transparent measured sequences retain this private accounting. Physical MATH MathKern is not applied at script attachment. A supplementary f/x/alpha script capture therefore remains a failing accumulated-width diagnostic, separate from the seven finite paint controls. No full script-kerning fidelity is claimed. The admitted
binary symbols use medium4mu atom glue and relations use thick5mu glue, alongside
the existing plus, minus and equals rules. This spacing changes paint, not stored
logical strings. Existing pi and ASCII glyph behavior remains pinned.
Physical MATH Bar fractions derive horizontal widths from operand advances and
actual italic corrections. Synthetic .06em-per-side fraction padding is confined
to NoBar stack clearance and the non-MATH fallback. A physical MATH Bar with
a direct Bar fraction in either operand sequence uses2mu clearance on each
side. Argument sequences are transparent, while script, radical and delimiter
children do not trigger this rule. This is the bounded native-qualified nested
bar normalization, not a new OpenType constant or a universal Office claim. First and second script sizes are relative to the root style size, with size
and optical alternate depth saturated at the second level. A radical degree
uses the second level. Covered mathematical italic glyphs and ssty alternates
change paint while the stored logical text remains intact. Missing MATH data
uses the bounded historical fallback. No external process participates in layout.

`InlineItem::Group` and `LineItem::Group` carry `baseline: Option<f64>`.
Finite values are normalized to the group height before line conversion. The
line breaker contributes the normalized value as ascent and the remaining
height as descent. Pagination positions that group against the resolved text
baseline. `None` preserves the original top-aligned group position, including
existing chart and drawing behavior.

## Word East Asian annotation layout

`w:ruby` and `w:em` both place a second, smaller line against a base line
without changing the base advance, so both lower to one `InlineItem::Group`
whose width is the base width and whose normalized baseline already carries the
annotation. The line breaker turns that baseline into ascent, which is how an
annotated line becomes taller and reaches the paginator through the existing
natural-advance path.

A ruby annotation is carried inline by its owning `w:r` as
`RunContent::Ruby(CT_Ruby)` and inherits enclosing document defaults, table
style run properties, paragraph style and outer run character style and direct
properties before applying inner `w:rubyBase` or `w:rt` run properties. Layout
and Native staged publication share `complete_ruby_properties` over the
deterministic embedded-plus-bundled font tier whenever required properties are
missing: `w:rubyAlign` defaults to `center`, `w:hpsBaseText` truncates the
resolved primary visible base run size (11pt fallback) to `HalfPoint` (`floor(pt * 2)`),
`w:hps` truncates half that completed base size to `HalfPoint` (so 13.5pt base
yields 27 half-points and 13 half-points, 6.5pt, rather than rounding to 7pt),
`w:hpsRaise` truncates measured max base ascent plus phonetic descent under the
completed sizes into `0..=32767`, and `w:lid` selects the script-appropriate
language slot (`eastAsia` for East Asian, `bidi` for complex script, Latin
otherwise) with explicit empty values shadowing outer defaults to neutral
`"und"`.

Layout measures the base line and the phonetic line independently, places the
phonetic line at the true signed `w:rubyPr/w:hpsRaise` offset `r = halfpoints / 2`
relative to the base baseline in the `w:hps` size, and distributes it across
the base width per `w:rubyAlign`. With base ascent and descent `Ab`/`Db` and
annotation ascent and descent `At`/`Dt`, vertical extents are
`top = max(Ab, r + At, 0)`, `bottom = max(Db, Dt - r, 0)`,
`height = top + bottom`, base baseline `top` and annotation baseline `top - r`.
Negative raises place the annotation below the base and grow the lower extent
accordingly, while explicit positive vectors where `Dt - r <= Db` preserve
exact prior box geometry. The two distribute values widen the gaps between
phonetic glyphs, while the others move the phonetic line's origin.
`w:hpsBaseText` fixes the base line size, and the base line is centred when the
phonetic line is wider. Paragraph layout fingerprinting hashes ruby properties,
phonetic runs and base runs so any semantic ruby edit invalidates cached
layout. Text extraction returns the base line alone, because the phonetic line
is an annotation rather than content, keeping `ActualText`, SVG text, search,
redaction and round-trip XML in logical order.

An emphasis-marked run paints one mark glyph per non-space base character,
above the glyph box for every value but `underDot`, which paints below it. The
mark resolves through the same family the base character resolved through. A
mark codepoint that shapes to `.notdef` records one deduplicated diagnostic and
paints nothing, leaving the base text exactly as an unmarked run paints it,
which is the policy the uncovered-character path already follows. Marks never
change the base advance and never take part in line breaking. The marked text
is split at whitespace before it is grouped, so a marked run keeps the break
opportunities it had before the marks were added.

## The renderer's input

```rust
pub struct RenderInput {
    pub slides: Vec<ResolvedSlide>,
    pub media: HashMap<MediaId, MediaData>,   // deduplicated across the deck
    pub fonts: Vec<FontFile>,
    pub metadata: Option<DocumentMetadata>,
}
```

`RenderInput` is the rendering boundary. It contains only owned,
format-neutral `ResolvedSlide` values from `rpptx-layout`. Raw PresentationML
parts remain on the upstream assembly side of that boundary:

Presentation page lowering constructs `LayoutResult` with `structure: None`.
Its PDF remains on the existing untagged path, and the added semantic carrier
does not alter its visible elements, resources, or raster pixels.

`ResolvedContent::Group` carries frozen backend-neutral chart output. The
ordinary shape lowering path inserts that group below the graphic-frame
transform, exactly as it does other local shape content. No PDF or raster path
contains chart-specific logic. Because the group may contain labels already
shaped by the resolver, `layout_presentation_with_font_manager` consumes the
same `FontManager` that produced the group and then shapes ordinary slide text.

`ResolvedSlide::background` is an optional `ResolvedBackground`, either a
backend-neutral `Paint` or a shared `ResolvedImage`. `ResolvedContent::Image`
and `ResolvedShape::image_fill` use the same `ResolvedImage` structure, which
carries media ID, source crop, stretch or tile placement, declared DPI, and
rotation policy. It also carries the effective zero-to-one opacity derived
from the modelled blip `a:alphaModFix`. A background image lowers through the
existing picture path before every slide shape. A shape image fill lowers
through that path and its
concrete geometry clip before the shape stroke and text. It stays separate from
`ResolvedContent`, so picture-filled text retains both layers. Paint backgrounds
remain in `PageFrame::background`.

Linear-gradient paints already contain their final local-space axis. The
resolver applies DrawingML angle scaling and rectangle projection before this
boundary. A `rotWithShape="0"` linear fill crosses that boundary only when the
effective shape transform is unrotated and unflipped, where its local axis is
identical to the shape-relative result. A rotated or flipped case remains a
resolver diagnostic until the neutral paint contract can represent its
independent transform. Backends consume concrete endpoints without
reinterpreting `scaled`, the source fill bounds, or rotation policy.

```rust

pub struct SlideBundle {
    pub slide: CT_Slide,
    pub layout: Arc<CT_SlideLayout>,   // ~5 layouts shared by 200 slides
    pub master: Arc<CT_SlideMaster>,
    pub theme:  Arc<CT_OfficeStyleSheet>,
    pub notes:  Option<CT_NotesSlide>,
    pub hidden: bool,
    pub relationships: RelScopes,
}

/// A slide, its layout and its master each have their OWN relationship
/// namespace: "rId2" means three different things.
pub struct RelScopes {
    pub slide: HashMap<String, ResolvedRel>,
    pub layout: HashMap<String, ResolvedRel>,
    pub master: HashMap<String, ResolvedRel>,
}

pub enum RelScope {
    Slide,
    Layout,
    Master,
}

pub struct ResolvedRel {
    pub target: String,
    pub relationship_type: String,
    pub target_mode: Option<String>,
}

pub struct MediaData {
    pub bytes: Vec<u8>,
    pub content_type: String,
}
```

Relationship lookup requires an explicit `RelScope`, so equal identifiers in
slide, layout, and master parts never alias. Blips are resolved to bytes
**before** constructing `RenderInput` and keyed by `MediaId::from_bytes`. This
is why `embed_id` cannot survive the port, and it deduplicates a logo that
appears on every slide.

Upstream package assembly also constructs the source-neutral `ScopedMediaIds`
maps consumed by `ResolveCtx::resolve_slide_with_media` and records effective
render content types by resolved media ID. For admitted PNG/JPEG bytes these
transient types follow the sniff, including cached-chart previews. Stored package
and MediaData content types retain their original declarations. Only embedded picture relationships enter
those maps. The target must be present. Shared `classify_image_draw` gives sniffed
PNG and JPEG precedence over declared MIME types, admits a drawable bounded EMF,
and separates an undecodable raster from unsupported EMF or WMF. Known other
formats remain outside this decoder even when declared as a metafile. Empty or
unrecognized bytes declared as an EMF or WMF use that unsupported-format outcome.

PNG and JPEG preview admission retains the 16 MiB encoded and 64 MiB decoded
limits with checked dimensions. Adam7 preview accounting sums the actual seven
pass row sizes. A probed JPEG outside the 8-bit three-component layout and a
decoded PNG that changes neither black nor white preview remain the named
unresolved residuals. A recognized malformed raster records `could not be
decoded`. An unsupported metafile names `emf` or `wmf`. A declared MIME mismatch
does not discard a drawable sniffed PNG or JPEG. EMF bypasses this raster-preview
policy and uses the shared player's independent bounds. Owning relationships
retain their scope and failure reason for a visible bounds fallback.
Linked media remains diagnosed and no renderer performs
network access. Direct background picture fills use
the scope of the slide, layout, or master that
supplied `p:bg`. Theme-referenced picture fills are rejected
precisely until a theme media scope exists. They never fall back to a same-named
identifier in another scope.

Decoded PNG colour channels are straight alpha until the shared raster backend
constructs a tiny-skia pixmap. That ownership boundary premultiplies RGB once
with tiny-skia's byte rounding. PDF image data remains unchanged, and fully or
partly transparent stored RGB cannot add colour during raster composition.

Audio and video package relationships remain upstream of `RenderInput`.
Media-aware assembly reads their typed playback settings and timing commands,
but only a separately resolved poster relationship can contribute `MediaData`.
The combined facade result therefore synchronizes page and playback state
without adding a positioned audio or video element or a codec dependency.
Animation export reuses that prepared assembly and encodes only its opaque page
pixels. It does not admit audio or video payloads to `RenderInput` or to either
output encoder.

The same assembly step constructs `ScopedChartResources`. Each internal chart
relationship resolves against its producing part, parses the target as
`CT_ChartSpace`, and stays in the slide, layout or master map that owns its
identifier. External, missing-target and invalid resources remain typed
failures for contextual diagnostics. A same-named identifier in another scope
is never consulted. The resolver consumes these maps before `RenderInput` is
constructed and freezes either native group content, cached-picture content or
a labelled bounds fallback.

The corpus renderer and integration tests call the same crate-local package
rendering function. Relationship assembly, media admission, chart parsing,
resolution and ordinary renderer lowering therefore have one production path.

An OLE payload remains raw for serialization. Its optional standard fallback
`p:pic` is an upstream projection only. When that picture has an embedded PNG
relationship in the producing part scope, it crosses the renderer boundary as
ordinary `ResolvedContent::Image` and uses the graphic-frame bounds. The
diagnostic states that the static preview is visible while embedded OLE
interactivity is not rendered. Missing previews, linked or unresolved media,
and non-PNG media retain the visible bounds fallback. In particular, a WMF
preview is not passed to a backend that cannot decode it.

The same relationship scopes project hyperlink relationships with
`TargetMode="External"` into `ScopedHyperlinkTargets`. Internal package targets
never enter that map. The resolver uses the producing shape's scope so equal
relationship identifiers on a slide, layout, and master cannot alias.

An uncropped rectangular stretch picture that rotates with its shape lowers to
one image in local shape bounds. Source crop clamps each edge to the zero-to-one
range, rejects an empty retained width or height, expands the source image
rectangle, and clips it to the destination and picture geometry. When picture
content does not rotate with the shape, stretch and tile coverage expands to
the rotated geometry's axis-aligned bounds before inverse rotation, then clips
to the rotated picture path. Picture content is emitted before its outline.
An image whose effective opacity is below one is wrapped in a
backend-neutral identity group. This applies once to the complete stretch or
tile layer and therefore reaches SVG, PDF, and raster output without backend
picture exceptions. Slide, layout, master, background, and cached-preview
pictures use the same lowering path. Enclosing shape and animation opacity
multiply the picture group opacity.

Tile size starts from probed pixel dimensions. A positive declared blip DPI
overrides both embedded axes, embedded DPI overrides the 96 DPI fallback, and
the existing truncating native-size conversion supplies EMU before conversion
to points. Translation, fractional scale, alternating axis flips, nine-way
alignment, source crop, and `rotate_with_shape` are applied in presentation
lowering. Repeats use deterministic row-major order and are bounded by element
and cloned-media byte limits before allocation.

## PowerPoint displayed field assembly

Static and timeline presentation paths pass the displayed start into their
substantive layout assembly. Existing render entry points retain start one and
RenderInput retains its existing fields. Uncached slide-number fields evaluate
in that same layout pass. Physical page indices remain independent. Split uses
centered incoming or outgoing clips. Cover moves the incoming page and uncover
moves the outgoing page, with checked effect-specific directions. Invalid
parameters remain diagnostic instead of silently selecting another effect.

## Authored Word page appearance and note references

New footnote and endnote reference runs and note-body markers carry their matching
FootnoteReference or EndnoteReference character style. Missing authored character
styles define superscript through the existing style provider. Producer styles
are retained. Effective superscript and default note superscripting remain
mutually exclusive, so reference paint is raised once.


Qualified Word2010 solid text fill projects an RGB colour and alpha while
retaining its original extension source. Gradient representations remain opaque. Style merging transports this
semantic fill with direct-property precedence, without copying arbitrary
opaque extensions. Anchored DrawingML text rotates around its resolved local
centre. Authored text watermarks use the standard `textPlain` text warp in
DrawingML body properties while retaining real styled text and the VML
fallback. A declared Word2018 capability choice retains solid text fill, with a
native Word-compatible type136 textpath VML fallback in the same physical owner.
The run-level selector recognizes the exact live Word2018 and WPS
capability pair for the authored anchored plain-text watermark. It
qualifies the complete choice, its single graphics and text-box path,
and its modeled namespaces before paint selection. The inactive branch and the capability declarations remain
in the retained source. The complete source owner is fingerprinted
before publication. Text watermark authoring admits only opacity 0.5, with a named
atomic unsupported error for other valid-range values before any owner allocation.
Legacy VML authoring and image opacity retain their separate contracts. Full-range
DrawingML text opacity is deferred to F-X219 in S95.
Generic text boxes retain their existing representation. Picture
alpha and rotation are projected only from the admitted picture chain, then use the existing image group opacity and affine paint
path. Ordinary pictures with no effects retain their existing representation.

Explicit superscript or subscript note references use the font size and
baseline offset already resolved from effective run properties. A reference
without those vertical styles receives default note superscripting once.
Explicit half-point position shifts remain additive. Both note streams use
the same rule for cold and cached layout.

A selected page-border edge retains complete child source. Authoring an
explicit literal colour removes only its qualified theme colour selectors.
Foreign attributes and opaque children remain exact. Duplicate recognized
edges refuse rather than silently selecting or adding another edge. Native
print-background preferences and host font substitution do not establish
repository paint parity.

Word page backgrounds (`w:background`) paint in Print Layout and PDF output
only when `w:displayBackgroundShape` is enabled in `word/settings.xml`
(ECMA-376 Part 1, 17.15.1.26). When omitted or false, pages keep their white
surface even if a `w:background` color is present in `word/document.xml`.

## PowerPoint sampled fills and script faces

The concrete Grid paint carries finite bounds, column and row counts and a
bounded owned RGBA palette. PDF emits coloured type1 tiling resources, raster
uses a nearest-sampled repeat texture, and SVG emits an equivalent user-space
pattern. Grid heap capacity is included in the shaping cache byte budget.
PowerPoint's54 preset patterns use source-derived64-by64 palette weights and
an8pt logical tile. Raster engines may differ in pixel phase and antialiasing,
so program geometry, palette and mask ownership remain separately testable.

Supported centred circle, rectangle and shape path fills sample source stops
within the original fill geometry. PowerPoint two-endpoint gradients and
mirrored three-stop endpoint gradients use channel-directed gamma1.875 with
linear alpha. Other stop lists remain linear. This applies at PPT resolution,
including linear fills, and leaves Word colour and shared Paint interpolation
unchanged. Unsupported tile rectangles, flips and path geometries diagnose.

Mixed-script text and fields select the resolved Latin, East Asian and
complex-script faces at script boundaries before shared shaping and fallback.
ASCII spaces (`U+0020`) take the run's Latin slot even immediately after a CJK
character rather than inheriting the East Asian half-em space advance. Tab
characters inside slide run text emit `InlineItem::Tab` against PowerPoint's
72 pt (one-inch) default slide tab interval. Stretched picture fills preserve
bounded finite negative `a:fillRect` insets (down to `-100.0`, expanding the
image beyond the shape bounds for clipping while keeping `1 - l - r > 0` and
`1 - t - b > 0`), whereas source crop (`a:srcRect`) retains its existing
`0..1` clamp. Ordinary character spacing survives directional and multilingual
reshaping. JPEG quality applies only to JPEG, transparency only to PNG, and
slide indices and DPI validate before layout. Caller fonts supply one
deterministic bundle to slide, archival, notes and handout exports.

## Word document-operation layout boundaries

Calculated Python page_count uses deterministic native layout and the existing caller-font options. Producer app-properties page counts remain cached metadata. Word and character counts use accepted body content and exclude related-story presentation labels. Equation insertion converts before candidate publication. Inline and display snapshots preserve occurrence boundaries, and display conversion returns one ordered result per native equation child plus wrapper diagnostics. Conversion does not infer display intent from whitespace.

Checkbox display runs bind the selected checkedState or uncheckedState scalar and font together. Genuine caller faces retain the qualified font provider precedence. Original source scalar and state-font facts remain unchanged by semantic font fallback. PDF and raster acceptance must distinguish actual painted glyph selection from mere resource presence.

## Editable branding inheritance

Rendering resolves current persisted master, layout and theme owners through
the same inheritance chain as imported decks. Master pictures appear on linked
slides only when both effective layout and slide showMasterSp flags permit
them. Ordinary layout pictures require the effective slide flag. Slide-owned
shapes and occupied placeholders remain visible, including inherited geometry
and styling. Uninstantiated master and layout placeholders remain unpainted.
Layout pictures remain layout-owned. Master paragraph defaults and actual theme colour/font
resources affect inherited properties without replacing explicit slide values.

Background detachment preserves the current effective fill and its image scope.
Explicit imported layout mapping can change inherited geometry or appearance,
but does not rewrite direct slide coordinates or content. Imported resources
remain bounded to the preflighted selected closure. Deterministic physical font
registration and the pinned Word tint convention remain unchanged.

Destination-formatting slide import uses destination inheritance by default.
Opt-in source formatting resolves the copied actual layout, master and theme,
including inherited fonts, colours, placeholder geometry and notes resources.
Presentation-global source table styles and embedded font programs preserve
the selected source appearance without changing unrelated destination owners.
Caller-font precedence, checked embedded decoding and deterministic fallback
rules remain shared with ordinary rendering. Source and imported render
comparisons use the same actual geometry and font inputs with comparison
criteria fixed before measuring output. A graph copy or nonblank image alone
is not native appearance or pixel parity evidence.

Qualified shape, picture, connector, graphic-frame and group drawing properties with hidden=true or hidden=1 do not paint. A hidden group drops its descendants. Missing and false flags retain ordinary rendering. Selected AlternateContent chart choices use their own drawing owner. The same traversal applies to slides, layouts, masters, notes and handouts. Semantic export retains hidden-shape text and chart data. The reader uses the actual qualified cNvPr owner and retains its raw bytes, including foreign attributes and children. LibreOffice may materialize master visibility as hidden layout pictures during save and reopen.

## Word table topology and physical pictures

Checked empty-row creation copies admitted last-row formatting and logical occupancy without copying content, related media or document-wide identities. New rows clear vertical-merge continuation. Column operations use logical grid coordinates and the selected reference column for widths and cell properties. Insertions expand crossing spans, preserve omitted cells and reject unsupported opaque-property cloning. Deletion retains consistent grid and cell widths and refuses the final column. Splitting restores the complete merge region and keeps each original member's content and producer identity at its leftmost resulting cell. Only admitted cell formatting is copied into newly materialized empty cells. An ordinary cell stays unchanged. Every structural operation stages the document and reopens before publication.

Picture inventory identifies one physical DrawingML owner by its checked story, paragraph occurrence and unchanged source. Two drawings sharing media remain distinct. Inventory returns owned image bytes, content type, extent and metadata, while refusing ambiguous alternate representations. Resizing transports only qualified owner extent edits onto the original source and retains crop, metadata, relationships and unmodelled XML. The native relationship-wide compatibility method remains distinct. Supported configured imports allocate media on the actual body, cell or related-story part before one atomic publication.

## Read-only fit and count consumers

PowerPoint CLI fit and Python fit_report consume the common authoring solver's
read-only FitReport. They retain owner contexts, admitted table cells, empty
frames, measured/stored scale, hypothetical needed total scale/reduction,
quantized and persisted trial containment and provider diagnostics. Trials
report points, stored bounds EMU and integer solver scale/reduction values in
hundred-thousandths. Unsupported mandatory owners are named with their cause and do not vanish or
abort the deck. The cause is published once on every non-empty unsupported
frame, whether that frame has a measurement context or is contextless. The CLI
exits 1. A table cell whose stored measurement fits the width and not the
height overflows only when the grown table's transformed rectangle leaves the
page. A cell whose stored measurement does not fit the width stays overflow.
The test uses the shared row growth and `shape_transform`, including rotation
and flip. `needed_scale` stays the stored-row hypothetical. A repeated shape id
is measured and named once for every later physical leaf. `refresh_autofit` and
`fit_text_at` still refuse. A notes placeholder whose idx matches no
notes-master placeholder is measured from the single notes-master placeholder
of its type, on the read-only fit path only. Zero or several type candidates
after a successful collection are reported, not guessed. A master-key collision
that collection already rejects stays a checked error. No permitted fitting
trial retains a null needed scale. Caller fonts use
the same strict preparation and deterministic bundled fallback as rendering.
The report does not mutate autofit or save the presentation.

Word inspect page counts and combined layout-backed field updates use the
native deterministic layout provider. Accepted-main-body word and Unicode
scalar counts remain distinct from layout page counts. Unsupported field
switches and intentionally retained dynamic header/footer caches keep their
provider diagnostics, and omitted explicit date context never reads a clock.

## Embedded face selection across exports

Caller faces form the highest selection tier, followed by document-embedded
faces, then the existing bundled/system fallback policy of the entrypoint.
Within each tier, exact family, explicit alias and label-derived alias lookup
retain CSS stretch/style/directional weight selection. Embedded aliases retain
regular, bold, italic and boldItalic face identity. Aliases share one physical
immutable font body rather than copying bytes per reference.

Word admits embedded faces when embedTrueTypeFonts is absent or true and
skips them when explicitly false. PowerPoint requires embedTrueTypeFonts=true
for its embedded rendering tier. Supported sfnt/EOT data enters the same font
manager used for slides, notes, handouts, fitting and timelines. Compressed EOT
or unsupported Word payload does not become a decoded font. Explicit caller
faces still override a closer-style embedded match. Deterministic entrypoints
resolve fallback from the bundled inventory without discovering system fonts.

PDF, raster and supported SVG exports consume the selected layout font body
and face instance. Read-only layout/render consumers keep source and retained
physical owners unchanged. Word caches and reusable engines include exact
embedded source identity, settings and aliases in their retained context.
Equal/no-op updates preserve cached identity, and changed font input invalidates
only through the existing native provider.

### Native Office font consumption

Own-renderer face selection remains distinct from native Office behavior.
PowerPoint's positive regular and bold output uses separate actual font glyph
streams whose outlines and advances agree with the prepared faces. Its
pre-save, post-save and normal-reopened PDFs retain the same text geometry and
raster output. Missing, disabled and raw-format controls use measured fallback
faces. A changed-font control must differ in real glyphs and metrics, not just
in a resource name.

Native Word is bounded by the [documented one-font-per-name implementation](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/22da0d03-7202-4731-9518-b96bfbe4de61).
A paired uninstalled family can paint the actual regular font with synthetic
bold before any native save, and native saving can leave its bold part empty.
A separate bold-body control in the regular slot proves that body can load,
without proving bold-slot or multi-face family selection. A proper embedBold-only
control has no embedRegular entry and uses an ordinary bold run. Its native
selection is qualified for the tested Word16.114 build26101123 control:
its actual glyph outlines and advances match the prepared Bold body initially,
after native save and after normal disk reopen.

The same Word build does not select the prepared Italic face in the tested
regular-plus-italic family. All three phases use Regular outlines and advances
with a shear transform, producing synthetic slant. Native save leaves the
Italic font part empty. Genuine multi-face family support remains unqualified.
The accepted investigation outcome documents this native limitation. It does
not rename families, rewrite run semantics or change font-table serialization.
Other controls whose PDF paint state is unsupported by the observer supply no
face-selection verdict. HLD12 defines the evidence boundary.

For Word's system-font layout path on macOS, also discover installed Office
`.ttf` and `.ttc` faces (in deterministic sorted filename order) from local
Microsoft Word application bundles (`DFonts/`), adding them to Word's system
database after ordinary OS font discovery while skipping macOS-duplicated core
system files (`arial.ttf`, `arialbd.ttf`, `arialbi.ttf`, `ariali.ttf`,
`ariblk.ttf`, `times.ttf`, `timesbd.ttf`, `timesbi.ttf`, `timesi.ttf`,
`Verdana.ttf`, `Verdana Bold.ttf`, `Verdana Italic.ttf`,
`Verdana Bold Italic.ttf`, `ComicSansMSBold.ttf` and
`TrebuchetMSBoldItalic.ttf`). This discovers Office
families including Aptos, Calibri, Cambria (with Cambria Math), Candara,
Consolas, Constantia, Corbel, Century Gothic, Book Antiqua, Bookman Old Style,
Baskerville Old Face, Century Schoolbook, Gill Sans MT, Garamond, Franklin
Gothic, Palatino Linotype, Segoe UI Symbol, Wide Latin, MS Gothic, MS Mincho,
Yu Gothic, Yu Mincho, Microsoft YaHei, SimSun, Microsoft JhengHei, Malgun
Gothic, DengXian, Batang and Lucida Sans Unicode. Loaded Office weight
subfamilies whose OpenType Name ID 16 differs from legacy Name ID 1 (`Calibri
Light`, `Aptos Light`, `Aptos SemiBold`, `Aptos ExtraBold`, `Aptos Black`,
`DengXian Light`, `Dubai Light`, `Dubai Medium`, `Malgun Gothic Semilight`,
`Microsoft YaHei Light`, `Microsoft YaHei UI Light`, `Yu Gothic Light`,
`Yu Gothic Medium`, `Yu Gothic UI Light`, `Yu Gothic UI Semilight`,
`Yu Gothic UI Semibold`, `Yu Mincho Light` and `Yu Mincho Demibold`) are also
registered under their Name ID 1 family at normal weight without colliding
with their base family. When an Office symbol face file
(`symbol.ttf`, `Wingdings.ttf`, `Wingdings 2.ttf`, `Wingdings 3.ttf` or
`webdings.ttf`) exists and loads, it replaces prior macOS system faces of that
family via a fresh compacted database so Word's Unicode BMP PUA subtables win
over non-PUA system faces while missing or unreadable Office files preserve
existing system faces. The MS Gothic
collection supplies MS Gothic, MS UI Gothic and MS PGothic with their original
family records and face indexes. Existing style synthesis applies when a family
has only a regular face. Both accepted and tracked system-font views use this
discovery path. Caller font bytes and document-embedded faces retain their
precedence. The existing exact-family lookup still precedes alias fallback.
Deterministic Word layout and the shared PowerPoint font manager keep their
existing font sources. PDF export with caller-provided fonts uses the same
bundled default and explicit system-font option as ordinary PDF export. An
empty caller list produces the same bytes for the same options.

The installed Batang collection exposes its own Batang, BatangChe,
Gungsuh and GungsuhChe families and face indexes. When a primary
family remains unresolved, the macOS Word system path tries the
document's single `w:fontTable/w:font/w:altName` value by exact
family before generic substitution. A remaining unresolved request
uses ordinary fallback. The caller alias and embedded or resident
primary lookups precede the document alternate. Values with an
ambiguous primary or a comma list keep the ordinary fallback.
When a primary requested font family name itself is a CSS comma-separated list
(such as `"Calibri", Arial, sans-serif`) and direct lookups miss, resolution
trims quotes and tests each concrete family in order before applying any
declared CSS generic family (`sans-serif`, `serif`, `monospace`, `system-ui`).
Internal glyph-coverage candidates use their own family names directly.
A reusable system layout transfer requires matching document alternates.
The source and deterministic layout retain their original font policy.

In macOS Word system-font layout, the four observed Arial PostScript names
`ArialMT`, `Arial-BoldMT`, `Arial-ItalicMT` and `Arial-BoldItalicMT` resolve
against installed Arial faces. Run formatting selects the style. A name
that includes a style still follows the run's formatting. Caller and
document font precedence and ordinary missing-family fallback still apply.

Neither that native limit nor fallback weakens genuine regular, bold, italic
and bold-italic selection in our renderer or caller overrides.

Font names reach resolution decoded, so
`w:rFonts w:ascii="Courier&#32;New"` resolves as `Courier New`.

## Word layout compatibility rules

Word compatibility-15 justification may fit an additional word at an
automatic break or on a qualified final word that would otherwise wrap,
using up to one quarter of the advances of ordinary inter-word spaces
when wrapping would require at least twice as much relative inter-word
space expansion as the relative compression needed to fit
(`expand_without >= 2.0 * compress`, or when the prefix before the
overflowing word has no inter-word spaces).
The Word line breaker applies the required reduction to the eligible
shaped space glyphs, keeping the hanging spaces at their natural
advances. It uses the same fit around a floating drawing. The policy
applies to left-to-right lines with provable space glyph ownership,
including a leading numbering marker and its fixed left tab. Final lines
that fit naturally keep their unexpanded, uncompressed geometry. Explicit
breaks and other alignment policies retain their existing fitting and
painting behavior.

When a standalone variation selector shapes to no glyphs in a face without a
space glyph, Word's layout uses the existing space-glyph fallback to preserve
a zero-width logical cluster and its source span. Word run spacing leaves
that detached cluster at zero width. A selector attached to a visible
character uses the normal shaping path and physical face.

An ordinary final line containing only unpainted ASCII spaces takes its
vertical metrics from its resolved paragraph mark. The authored spaces keep
their horizontal layout and source ranges. Visible text and decorations
retain run metrics. Exact line height and explicit break policies apply as
before. This distinction affects the body band when a selected footer has
large formatting on invisible spaces.

Run-property merging clears an inherited literal font slot when an overriding
theme font is specified for that slot, and clears an inherited theme font when
an explicit literal font overrides it. Built-in font mapping matches requested
family names case-insensitively, maps Office 2024 and Microsoft core faces
(`Aptos`, `Constantia`, `Corbel`, `Candara`, `Helvetica`, `Times`, `Arial
Narrow`, `Bookman Old Style`, `EB Garamond`, `Palatino`, `Courier`) to metric
substitutes, and includes `Liberation Serif` behind `Caladea` for `Cambria` so
Cyrillic and Greek runs retain serif fallback.

When the document supplies a run-default property record (including a
self-closing `<w:rPr/>`) and a paragraph text run (including `<w:del>` deleted
text, runs paired with `<w:commentReference/>`, and ordinary list markers) has
neither a literal nor a theme family in either Latin slot after cascading, Word
layout requests Times New Roman for ASCII, qualified Latin, and common Unicode
general punctuation (such as dashes, curly quotes, and bullets). Mixed scripts,
generated note labels and field values use their existing font selection.
The existing font providers resolve the physical face and bundled
substitutes. Direct, named-style and theme families keep their precedence.

In an explicit Word run-font slot with a comma-delimited value, layout
requests the trimmed first segment if it is nonempty and begins without
a quote. The remaining names supply no candidates. Empty and quoted first
segments keep the original request for provider fallback. This rule applies
after the run style cascade and preserves the authored attribute, existing
slot precedence, and literal names obtained from themes.

On an active Word section line grid, ordinary ASCII text takes enough whole
grid rows for its natural extent. Proportional spacing multiplies the
grid pitch, and the line uses the greater of that advance and the
natural row floor. An at-least value similarly sets a minimum advance.
A direct paragraph snap setting controls the line advance independently
of the run's character pitch. Ordinary lines with en spaces and curly
double quotes follow the direct vertical opt-out used by the surrounding
text. Other script and structural lines keep their prior grid eligibility.

Ordinary horizontal body text with a direct positive exact line height
uses a baseline at 0.8 times that height under omitted, auto or baseline
text alignment. This paint rule applies to lines of ordinary text with
unshifted baselines and a font size within the line height. It keeps
the authored line box and flows through normal, bounded and obstacle
layout. The rotated, frame and other alignment policies remain separate.

Explicit paragraph `space_before` applies on Page 1 and after section breaks
(and after `<w:pageBreakBefore/>` in legacy compatibility modes below 15),
while collapsing at the top of soft-wrapped continuation pages and columns,
after `<w:pageBreakBefore/>` in `compatibilityMode >= 15`, and after standalone
`<w:br w:type="page"/>` paragraphs for ordinary and numbered-list followers
without paragraph borders, shading, anchors or wrapping obstacles. On a 648 pt page, 31 lines of 14 pt with 30 gaps of 7 pt
fit with 4 pt to spare. An explicit 6 pt opening space moves the last line
to the next page. HTML auto-spacing (`beforeAutospacing` and
`afterAutospacing`) resolves to 14 pt in modern compatibility mode and 5 pt in
legacy mode, suppresses before-spacing at the top of a page or table cell, and
suppresses after-spacing at the bottom of a table cell. In the default HTML
spacing mode, consecutive resolved list paragraphs in direct horizontal body
flow suppress each facing automatic side. Explicit spacing still applies.
A section boundary or explicit page or column break separates the flows.
An authored line break stays inside its paragraph. Adjacent paragraphs sharing a resolved style apply single-sided
`w:contextualSpacing` across body, table-cell and header/footer flows: each
paragraph with `w:contextualSpacing` enabled collapses its own facing spacing
against a same-style neighbor, while `w:val="0"` preserves that paragraph's own
spacing.

List numbering markers cascade formatting from paragraph style and table run
defaults through `w:pPr/w:rPr` to `w:lvl/w:rPr` with theme font resolution.
When a `Symbol` list marker renders through a bundled substitute face, its
vertical source metrics come from Windows `Symbol` OS/2 (`2059/2048` em
ascent and `450/2048` em descent). An ordinary list marker can raise a
natural line's ascent. The visible paragraph text supplies descent, or
the paragraph mark supplies it when the line has only a marker. Use the
full marker extent if neither text nor a paragraph mark has metrics. An
empty soft-break continuation takes metrics from nearby authored text or
from the paragraph mark when the paragraph holds only a list marker.
Exact line spacing keeps its authored advance. Lines whose text runs
are all superscript/subscript
or whitespace-only retain at least the unscaled paragraph-mark line height.
Medial ASCII hyphens between an alphanumeric character and a digit expose a
line-break opportunity while preserving leading minus signs intact. On
ungridded multiple-line-spacing paragraphs (`factor > 1.0`), trailing
inter-line leading below the last line's descent does not force a page break,
including when pricing the closing opening line of a `keepNext` chain. A
`keepNext` chain taller than a full page stays on the current page when its
first paragraph fits rather than leaving a blank gap.

Non-exact `w:trHeight` minimums add vertical cell margins, and interior
horizontal border bands are absorbed when vertical cell margins are non-zero.
Tables with fixed layout, explicit `dxa` table width, or explicit `dxa` cell
widths retain their declared grid widths without shrinking to the text column,
while tables without explicit `dxa` widths clamp an overflowing grid to the
text column, and centered or right-aligned overwide tables overhang
symmetrically into the page margins. Multi-page floating `w:tblpPr` tables start on the current page
whenever their opening unit (contiguous header prefix plus first body row, or
single row) fits, split remaining rows across continuation pages, repeat their
contiguous row-0 header prefix when it fits with room for the continuation row,
and record their first-page wrap slice on any page. Nested tables and empty
no-op `w:tblpPr` declarations stay in flow, absent `w:horzAnchor` defaults to
`column`, wrap lookahead excludes floating-table heights and stops at manual
run-level page breaks, and body content controls and table styles participate
in wrap detection. Repeating `w:tblHeader` rows apply only to a contiguous
prefix starting at row 0 (skipped when every row is a header or when headers
cannot fit with the continuation row), and flowed tables move a header prefix
with its first body row rather than stranding an orphan header at page bottom.
Table alignment honors `w:bidiVisual` (defaulting `Start`/absent to the right
margin minus `tblInd` and `End` to the left margin), percentage `w:tblInd`,
row-level `w:trPr/w:jc`, and explicit end-tag (`Event::Start`) leaf properties
on `w:tblPr`, `w:trPr`, `w:tblBorders` and `w:tblCellMar`. Inline `wps:wsp`
and `<wpg:wgp>` group-shape textboxes render text, fills and `<a:ln>` strokes
while preserving dynamic field paint policies (`PAGE`, `NUMPAGES`, `SECTION`,
`SECTIONPAGES`, and `PAGEREF`) through page-level field
substitution, with picture `embed_id` taking precedence
over `pic:spPr`. Shapes with `image_fill_embed_id` render their picture fill
regardless of preset geometry (except lines). On-demand VML projection
(`CT_R::legacy_drawings`) renders inline and floating `<w:pict>`, `<w:object>`,
and non-DrawingML `<mc:AlternateContent><mc:Fallback>` shapes, textboxes
(admitted through `admit_word_xml`), groups, lines and pictures across body,
table, header and footer stories while preserving retained XML byte-for-byte
and excluding watermarks, horizontal rules and already-selected DrawingML
choices. The shared PDF image decoder supports TIFF rasters (RGB, RGBA,
grayscale, CMYK and 1-bit, including LZW and Deflate compression).

## Framed paragraphs, cached TOC fields and raster contact sheets

Body paragraphs carrying a non-drop-cap `w:framePr` element lay out to their
declared frame width when present and position out of the vertical text flow
through the shared horizontal and vertical anchor resolver (`hAnchor`,
`vAnchor`, `xAlign`, `yAlign`, `x`, `y`, `w`, `h` and `hRule`). Frame
properties inherit attribute-by-attribute across paragraph styles and direct
paragraph formatting via `CT_FramePr::merge_from`, with `w:x`/`w:xAlign` and
`w:y`/`w:yAlign` clearing mutually exclusive inherited axis siblings when the
overriding layer sets the other half. Consecutive body paragraphs sharing
identical resolved `w:framePr` properties group into a single frame box, and
non-`none` wrap modes publish keep-out rectangles to surrounding page text.
Page-anchored frames (`vAnchor="page"`) with an explicit positive `w:y` and no
`yAlign` clamp upward to `(page_height - height).max(0.0)` when their bottom
would overflow the page height.
Body paragraphs clear `WrapType::TopAndBottom` and `w:wrap="notBeside"`
obstacles on a per-line basis whenever a line's vertical band `[line_top,
line_top + line.height)` intersects a clearable keep-out interval, matching
furniture wrap behavior. Inline `<w:smartTag>` and `<w:customXml>` wrappers
retained in `CT_P.extra_xml` project their nested runs and revisions in source
order through `raw_run_wrapper_content_in` (up to depth 16) without altering
raw XML roundtrip preservation. Exact-height table cells clip inline cell
content (`elements`) while leaving floating `wp:anchor` drawings
(`behind_elements` and `front_elements`) unclipped so anchored shapes and
pictures freely extend beyond the cell bounds. Anchored drawings inside a
paragraph split by non-vanished body
`<w:br w:type="page"/>` runs record their source-order `page_break_group`
(including `mc:AlternateContent` and legacy VML raw child positions) so each
break group's anchors place on their own page rather than collapsing onto page
one, and page-one wrap lookahead skips drawings belonging to later break
groups. Anchored drawings with `relativeFrom="line"` measure their vertical
offset from the anchoring line's top within the owning paragraph fragment
rather than the paragraph's top.

Word TOC paragraph style detection walks `w:basedOn` chains so custom styles
derived from `TOC1` through `TOC9` receive the same Hyperlink character-style
suppression for internal hyperlink entries and `TOC` or internal `HYPERLINK \l`
field results. When a cached TOC entry holds a non-empty stored display for a
`PAGEREF` field inside a generated TOC span, a TOC internal hyperlink or a
`_Toc`-anchored TOC paragraph, layout preserves that cached page number during
PDF and raster rendering unless an explicit field update replaces it. An
explicit TOC rebuild lays out its newly generated page references with blank
caches. It writes each resolved page into the same entry that requested it.
When section geometry exceeds the layout limits, rebuild returns the layout
error and preserves the original document. TOC insertion computes its tab
stop without pagination and uses the default 9360 twips on width overflow.

`Document::render_thumbnail_grid`, `render_thumbnail_grid_with_options` and
`render_thumbnail_grid_from_layout` composite laid-out document pages into
deterministic PNG contact-sheet grids with configurable `cols` by `rows`
tiling, subtle borders and bundled-font `Page N` labels underneath each tile.

When a Word document's `docDefaults/rPrDefault/rPr` record is present
and omits `w:sz`, non-complex-script, non-RTL runs, list markers,
cached field segments and empty paragraph marks whose resolved cascade
leaves `w:sz` omitted use 10 pt across body paragraphs, revisions,
hyperlinks, content controls, table cells, non-ASCII Latin text and
alternate families. Authored sizes anywhere in the style cascade,
explicit complex-script or RTL runs, alternate-drawing runs, empty
synthetic `CT_Styles` without styles, and wrapper-only
`<w:docDefaults><w:rPrDefault/></w:docDefaults>` retain existing sizing.
When a populated `word/styles.xml` omits `<w:docDefaults>` or omits
`<w:rPrDefault>` inside `<w:docDefaults>`, runs, list markers, cached field
segments, and empty or inline-object-only paragraph marks whose cascade omits
`w:sz` default to 12 pt, and those same unfonted Latin consumers default to
`Aptos` (matching Word 365 `Normal.dotm`). The paragraph cache includes direct
body ownership.

A Word document with an omitted paragraph-default record in `w:docDefaults`
(including an empty `w:docDefaults` element or an absent `w:docDefaults`
element in a populated `word/styles.xml` part) gives main-story body paragraphs
(including numbered items, revisions, property changes, paragraph-mark
revisions and content controls) and main-story table cells 8 pt after and
278/240 (1.15833) automatic line spacing after table-style, numbering-level,
paragraph-style and direct values resolve. A synthetic empty `CT_Styles` without styles keeps
neutral zero gap and single spacing. A present paragraph-default wrapper, with
either no child or an empty child, retains the ordinary zero gap and single
spacing. Explicit table-style, numbering-level, style and direct values keep
their normal precedence, including authored zero, automatic settings and
non-auto line rules. Frames, section-break carriers and secondary stories keep
their established resolution.

When `word/settings.xml` enables `<w:linkStyles/>` without declaring an
external `<w:attachedTemplate>`, layout applies Word 365's `Normal.dotm`
defaults (`12 pt` run size `w:sz="24"` and `w:szCs="24"`, `8 pt` space after,
and `1.15` automatic line spacing `276/240`) to `docDefaults` and clears those
conflicting overrides on `Normal` so `Normal` and derived body styles inherit
`12 pt`, `8 pt` after, and `1.15` spacing while table styles, theme fonts, and
direct paragraph or run overrides retain their normal cascade precedence.
Documents with `<w:attachedTemplate>` keep their authored `Normal` style
unchanged.

Right-margin comment balloons and page scaling in Word tracked view apply
only to comments that exist in `word/comments.xml`, carry a
`w:commentReference` in the body (including inside `w:del` in tracked
view) and do not span across a closing `</w:tbl>` boundary between
`w:commentRangeStart` and `w:commentRangeEnd`. Range markers without a
reference are suppressed, while table-crossing and body-level range endings
suppress right-margin balloons yet still paint range highlight fills and
vertical brackets when unresolved. Comment range start and end offsets resolve
in tracked projected-run character space (walking direct markers, inline
content controls via `markers_before`, tracked revisions, field results,
symbols, no-break hyphens and footnote/endnote labels while skipping
ruby groups and vanished run character width) and
expand across every wrapped line of single-paragraph multi-line ranges.
Same-page multi-paragraph comments with direct-body endpoints (including
multi-line wrapped endpoints, direct ranges,
post-revision direct terminals, and tracked insertion, deletion, or move
starts and terminals, including threaded replies) highlight every spanned
opening, interior and closing paragraph, ignore synthesized interior anchors
when identifying unique start/end body paragraphs, anchor parent and reply
cards at the verified terminal line, sort all right-margin cards unconditionally
by anchor Y before vertical stacking, wrap overlong tokens at character
boundaries to fit the card width, and emit deduplicated vertical brackets
at the opening start and closing end. In tracked view, empty next-page section
breaks carrying `<w:pPrChange>` or non-authored revisions coalesce after full
pages, unrevised empty vanished paragraphs collapse to zero height while
tracked vanished paragraphs carrying change bars remain intact, revised
direct-body paragraphs retain `<w:docGrid>` line-grid policy, commented direct-body paragraphs retain horizontal body baseline
policy, numbered list tabs inherit tracked marker underline and strike
decorations, and tracked edits in rotated table cells emit left-margin row
change bars.

Table style resolution cascades base table-style `<w:tcPr>` layers (borders,
shading, `w:vAlign`, `w:tcMar`, and `w:noWrap`) beneath conditional
`<w:tblStylePr><w:tcPr>` overrides and direct table, row-exception, and cell
properties (honoring ECMA-376 cell-margin precedence edge by edge in both
autofit and final layout, and raising non-rotated `<w:noWrap/>` cells' autofit
minimum width to their single-line content width capped at available width).
Table row projection collapses legacy `<w:hMerge>` restart and continue runs
into logical column spans, and `ST_Border::Double` table cell borders paint two
parallel `thickness`-wide lines separated by `thickness` within the reserved
`3 * thickness` band. Table column width resolution sums logical `w:gridSpan`
across projected cells when selecting tracked `w:tblGridChange` histories,
inferring zero-width grids, or expanding a positive `w:tblGrid` backed by extra
physical cells, explicit overflow `w:tcW` widths, or tracked cell revisions,
and honors complete, mutually consistent explicit `<w:tcW w:type="pct">` column
proportions over a mismatched `<w:tblGrid>` when `<w:tblW w:type="pct">` is
authored (deferring to `<w:tblGrid>` when ragged `gridSpan` rows produce
conflicting column percentages or exceed 100% total width).
Split table rows preserve each continuing cell's top margin (`tcMar.top`)
across page breaks while suppressing the carried paragraph's `space_before`.
Flowed tables honor inter-row `<w:keepNext/>` on non-header,
non-`vMerge`-continuation rows when the keep-with-next chain overflows
remaining page space yet fits on a fresh page (accounting for repeating headers
without subtracting current-page footnotes, and moving an opening
`<w:tblHeader/>` prefix along when the first body row's `keepNext` chain
moves), and floating-table continuation header repetition matches flowed tables
by keeping repeating headers above oversized indivisible continuation rows.

Header and footer frames treat zero width (`w:w="0"`) as automatic story width
rather than `1 pt`. Those declaring `w:yAlign="inline"` stay at the current
furniture flow origin rather than adopting a later flow paragraph's spacing,
and advance furniture flow height (without double-counting internal frame
`flow_gap` or trailing `space_after`, including when `w:hRule="auto"`) so
header and footer clearance and footer origins account for the inline frame.
Empty paragraphs containing only a trailing run-level page break coalesce on
full pages and with immediately following empty next-page `<w:sectPr>`
paragraphs even when carrying tracked revision change bars. Paragraphs that
open with an empty leading run-level `<w:br w:type="page"/>` before following
content also coalesce onto a full occupied page rather than overflowing to a
blank page and breaking a second time, and shaded or bordered paragraphs ending
with a trailing `<w:br w:type="page"/>` suppress the empty post-break sentinel
line when `splitPgBreakAndParaMark` is false while closing their shading and
bottom border on the pre-break page.
Inline `<wpg:wgp>` groups and `<wps:wsp>` shapes align their bottom edge to
the text baseline like inline pictures, and grouped `<pic:pic>` children honor
`<pic:spPr>` preset geometry clipping and `<a:ln>` border strokes. Consecutive
identical bordered paragraphs declaring `<w:pBdr><w:between/>` join into one
continuous border box with the `between` rule painted centered across the
inter-paragraph gap. Anchored drawings stably sort within behind-doc and
in-front layers by ascending `wp:anchor/@relativeHeight`, and paragraphs with
`<w:suppressLineNumbers/>` skip margin line-number emission. Numbering
resolution links paragraph styles via `<w:lvl><w:pStyle/>` when no direct or
style `w:numId` is declared, and aligns `w:lvlJc="right"`, `"end"`, and
`"center"` markers relative to the hanging or first-line anchor on left-aligned
and justified list paragraphs.
Per-line Word tracked change bars track item and break ordinals of edited tabs,
line breaks, and inline images, groups, or figures so unchanged lines stay
clean, and `w:tab w:val="bar"` stops paint `0.75 pt` vertical rules across each
rendered paragraph line (measured from the left margin in LTR and from the
right margin in RTL).

PDF image embedding decodes GIF first frames onto their logical screen
canvas with optional alpha masks, probes valid JFIF JPEGs whose optional
APP0 density fields are zero without failing decoding, emits `DeviceGray` for
1-channel JPEGs and `DeviceCMYK` (with PDF `/Decode [1 0 1 0 1 0 1 0]` when an
Adobe APP14 marker is present, and matching CMYK-to-RGBA conversion in direct
rasterization) for 4-channel JPEGs, and decodes 1-bit, 2-bit, 4-bit, 8-bit and
16-bit PNGs (non-interlaced and Adam7 interlaced, including `tRNS` single-color
transparency soft masks for Grayscale and RGB as well as indexed palettes)
within a 16 megapixel ceiling. Empty next-page and continuous section-break
carrier paragraphs still coalesce when carrying zero-width bookmarks,
`w:rPrChange`, or
`w:moveFrom`/`w:moveTo` paragraph-mark revisions (while `w:pPrChange` stays
non-coalesced), `<w:compat>/<w:doNotExpandShiftReturn/>` suppresses full
justification on lines ending in a soft line break (`<w:br/>`), and
`<w:compat>/<w:wpJustification/>` enables WordPerfect 6.x uniform glyph and
space compression on justified Word lines (including paragraph-final justified
lines) whose overage stays within `min(1.67 em, 5% of scalable width)`.

Side-wrapping floating obstacles (`wp:wrapSquare`, `wp:wrapTight`,
`wp:wrapThrough`, and VML `<w10:wrap side="...">`) honor `@wrapText` side
selection (`bothSides`, `left`, `right`, `largest`), subtract merged keep-out
intervals from the line band to
select the widest free horizontal slot, clipping parsed `<wp:wrapPolygon>`
contours (`wp:start` and `wp:lineTo` in `0..=21600` wrap coordinates) to each
line's vertical band for `wp:wrapTight` (convex outer span) and
`wp:wrapThrough` (disjoint scanline intervals), and push a line vertically below
clearable bounding obstacles when that slot is narrower than 18 pt (0.25 in)
or narrower than the line's leading unbreakable unit while the un-narrowed
line fits. The same narrow-wrap clearance applies to header furniture
(blocking vertical clearance and sub-sliver horizontal shredding only for
paragraph-relative obstacles owned by later header paragraphs so fixed
page/margin header anchors keep full clearance and header layout converges
monotonically), while footer furniture keeps its origin-convergent path.
Speculative future lookahead wraps extending past the page bottom and
paragraph-relative lookahead wraps owned by later blocks do not trigger
vertical clearance on earlier paragraphs (nor sub-sliver horizontal narrowing
that would shred an earlier paragraph and drag the owning anchor downward),
preventing runaway anchor drift while keeping horizontal side-wrapping around
narrow lookahead obstacles intact.

Font resolution strips legacy Windows codepage suffixes (`CYR`, `CE`,
`Baltic`, `Greek`, `Tur`, `(W1)`) and trailing weight or style suffixes
(promoting bold/italic flags only when exact family lookups miss) before
mapped and generic fallbacks. Common PostScript and modern sans/serif family
names (`ArialUnicodeMS`, `TimesNewRomanPSMT`, `Roboto`, `Ubuntu`, `Open Sans`,
`Minion Pro`, `Myriad Pro`, `Kaiti TC`, `Microsoft JhengHei`) map to installed
or bundled metric-compatible families (`Myriad Pro` resolves through `Segoe UI`
and `Selawik` before `Carlito`). Across both deterministic and system-font modes,
glyph-coverage fallback skips default-ignorable zero-width format scalars
(including U+FEFF BOM and U+200B..=U+200F) and splits mixed-coverage runs so
covered spans keep the primary face while only uncovered spans fall back. In
system-font mode, generic fallbacks stay class-aware (monospace, serif or
`Carlito`-first sans), and glyph-coverage fallback tries upright faces of the
requested family first while separating non-CJK symbol/Arabic coverage
(`Times New Roman`, `Arial`, `Segoe UI Symbol`, `Arial Unicode MS`,
`Apple Symbols`, `Lucida Grande`) from CJK coverage so deterministic
bundled-font mode keeps its existing fallback tier.

## Word pagination and bounded page-range rendering

An unpainted manual run page break and the immediately following empty
next-page section carrier share one physical transition in ordinary
single-column Word layout. The following section supplies the page
furniture and numbering. Visible carriers, independent intervening
paragraphs, pending footnotes, registered endnotes and other section
transitions retain their established pagination. Likewise, an empty paragraph
whose sole content is a run-level page break executes a single break on a full
page rather than overflowing onto a blank page and breaking a second time, and
leaves no trailing blank page when it closes directly into a next-page section.

When a non-continuous section specifies `oddPage` or `evenPage`, or specifies
`w:pgNumType w:start` when any section carries an active even header or footer
variant (loaded when `w:evenAndOddHeaders` is enabled) or `w:mirrorMargins` is
active and parity is opposite to the next physical page, pagination inserts a
completely blank filler page before that section so the section opens on the
required odd or even physical page. In tracked view, deleted complex dynamic
fields whose instructions are written with `w:delInstrText` (`PAGE`,
`NUMPAGES`, `SECTION`, `SECTIONPAGES`) still substitute live page and section
numbers rather than painting stale cached text. When a stylesheet omits
`w:default="1"` on every paragraph style, default paragraph resolution falls
back to a paragraph style named `Normal`. Inline header tables clear
overlapping wrapping anchored drawings while pinning only the later paragraphs
whose anchors pushed the table down. Flowed body tables that split across a
page boundary inside a vertical-merge (`vMerge`) span clamp the starting cell
box to the rows on the first page (preserving authored cell borders and
explicit `nil` overrides) and paint the originating cell's shading and borders
across the continuation rows on the following page without duplicating cell
text. When comment right-margin balloons are suppressed for cross-table or
body-level range endings, unresolved placed comment ranges still receive author
highlight fills and vertical brackets (unscaled with no markup band when no
visible balloons or margin revisions exist, and scaled alongside the markup
margin in mixed documents).


An otherwise empty direct body paragraph ending a section does not create
an overflow page when the following section starts on the next page.
Retain the section transition and the paragraph mark in the source.
This also applies to an inserted paragraph mark when Word draws no mark
on the overflowing blank line. Ordinary trailing blanks, visible or
explicitly forced breaks, and other section transitions keep their
usual pagination.

Standard OOXML list numbering formats (`ST_NumberFormat`) render visible
markers for decimal, Roman, alphabetic, half-width, zero-padded, full-width,
enclosed circle/fullstop/parenthesis, Japanese (`aiueo`, `aiueoFullWidth`,
`iroha`, `irohaFullWidth`, `japaneseCounting`, `japaneseDigitalTenThousand`),
Chinese and Taiwanese counting, traditional/zodiac/enclosed ideographs, and
Korean (`ganada`, `chosung`) sequences, while unrendered prose-text formats
advance counters without inventing markers.

A text-wrapping line break with `w:clear="left"`, `"right"`, or `"all"`
marks the preceding line non-justified and advances the following line below
overlapping clearable side-wrapping floats on the requested side(s). When a
multiple-line-spaced paragraph splits across two or more pages, each split
fragment's recorded body ink bottom excludes trailing empty leading below the
last placed line using the exact spacing flag applied during footnote
admission, so admitted footnotes stay on the page carrying their reference.


When a caller requests an explicit bounded page range (through
`rdocx-layout` `Engine::layout_up_to`, `Document::render_pages`,
`rdocx render --page` / `--pages`, `rdocx thumbnail --pages`, or Python
`Document.render_pages` / `render_thumbnail_grid`), `rdocx-layout` computes
`max_pages` from the highest requested page and runs lazy block preparation
with early-stop pagination whenever the document is eligible.

The conservative eligibility precheck inspects every rendered story (body,
headers, footers, footnotes, endnotes, and anchored or inline shape textboxes,
including nested fields) and falls back automatically to full-document layout
when any of the following is present:

- Forward-dependent fields: `NUMPAGES`, `SECTIONPAGES`, `PAGEREF`, `TOC`,
  `INDEX`, `TOA`, `BIBLIOGRAPHY`, `STYLEREF`, or `REF` with `\n`, `\r`, `\w`
  or `\p` switches. Plain `PAGE` and `SECTION` fields remain eligible.
- Normal endnotes, page-restarted notes (`eachPage`), wrapping drawings,
  potential wrapping body frames or floating tables, body content controls
  that can introduce wrapping blocks, or list numbering inside headers,
  footers or footnotes.

When eligible, the paginator prepares only the sections and body blocks needed
through page `max_pages` (preserving exact one-neighbor border-group collapse,
`w:contextualSpacing`, `keep_next` lookahead chains and `w:framePr` runs) and
stops immediately once page `max_pages` is finalized. Pages `1..=max_pages`
match full-document layout and raster pixels byte-for-byte. Truncated prefix
layouts never populate the full-document cache on `Document`. Requests whose
`max_pages` exceeds the document's true page count naturally reach document end
without truncating and preserve existing out-of-range error reporting. Full
layout (`max_pages: None`) executes unchanged.

Standalone DrawingML shapes, standalone `<pic:pic>` pictures, and legacy VML
drawings preserve `a:xfrm` and VML CSS rotation and horizontal or vertical
flips (flipping before rotating around the drawing center), VML `z-index`
layer ordering within behind-doc and in-front anchor bands, `<pic:spPr>`
preset or custom clip paths and `<a:ln>` strokes, `a:prstDash` and VML
`v:stroke/@dashstyle` dash arrays, and full ECMA-376 preset and `<a:custGeom>`
geometry evaluation through `oxml-drawing` (with adjust values from
`a:avLst/a:gd`). Fast paths for `rect`, default `roundRect`, `ellipse`, and
`line` remain unchanged when no custom geometry, adjust values, or dashes are
authored.

Table pagination restricts `w:tblHeader` split-locking to contiguous leading
header rows and clears `is_header` (recomputing `keep_with_next`) when every
row in a table carries `w:tblHeader`. Table cell borders paint `w:tl2br` and
`w:tr2bl` diagonals parsed from retained border XML with theme color
resolution, plus `triple` and the nine `thinThick*` and `thickThin*` compound
styles. Run underlines model all 18 ECMA-376 `ST_Underline` values and resolve
explicit `<w:u w:color>` and `w:themeColor` overrides (with tint and shade)
through style inheritance across text runs, multilingual spans, annotations,
and styled tabs. Full-page empty tracked page-break paragraphs without a
following next-page section break keep their overflow page while non-full-page
tracked page breaks before an empty next-page section break coalesce.

Table row pagination splits rows containing nested `CellBlock::Table` blocks
recursively up to depth 16, placing whole leading nested rows first and
splitting overflowing nested rows while keeping `TableSemantics` synchronized,
respecting `cantSplit` and vertical merge boundaries, and repeating contiguous
leading `w:tblHeader` rows on continuation fragments. Over-indented furniture
paragraphs (`text_right <= text_left`) evaluate wrapping obstacles against the
page content band in `line_reservations`, and footers carrying full-width
lower-page wrapping obstacles raise `margin_bottom` above the obstacle top
minus footer flow height without oscillating. Paragraph properties model East
Asian grid-unit spacing (`beforeLines`, `afterLines`) gated by an explicit
line-snapping `docGrid/@w:type` (`lines`, `linesAndChars`, or `snapToChars`,
preferring paired twip spacing when `docGrid/@w:type` is omitted or `default`)
and character-unit indents (`leftChars`, `rightChars`, `startChars`,
`endChars`, `firstLineChars`, `hangingChars`) scaled by the document `Normal`
base font size plus `docGrid/@w:charSpace / 4096.0` when the grid snaps
characters, plus `w:mirrorIndents` swapping inside and outside paragraph
indents on facing even pages. Run layout paints coalesced `w:rPr/w:bdr`
character borders (solid, double, dotted, and dashed), applies `w:rPr/w:w`
horizontal glyph scaling across shaping, line breaking, PDF `Tz` emission, and
raster glyph outlines, and routes uncovered East Asian slices inside mixed
runs through the run's declared `w:eastAsia` family before script-aware
system CJK fallback and sans-serif coverage fallback (with Traditional Chinese
`Kaiti TC` mapping to `Microsoft JhengHei` ahead of Simplified `KaiTi`).
Tracked autofit tables include retained `<w:cellDel>` columns and historical
`<w:tblGridChange>` widths so deleted columns never collapse to zero width,
and accepted view promotes orphaned `vMerge="continue"` cells when a deleted
`vMerge="restart"` row is removed. DrawingML `<a:headEnd>` and `<a:tailEnd>`
and VML `<v:stroke startarrow/endarrow>` render oriented arrowhead geometry
with filled-head stroke trimming across lines, connectors, and open subpaths,
and `<wps:bodyPr>` applies `wrap="none"` and `<a:normAutofit>` font scaling
and line-spacing reduction on shape textboxes. Paragraph autospacing accepts case-insensitive `ST_OnOff` values (`1`, `true`,
`on`), collapses HTML list autospacing between consecutive numbered body
paragraphs only when they resolve to the same `w:abstractNumId` (across any
`w:numId` or `w:ilvl` sharing that abstract definition), and shape textboxes and footnotes or endnotes apply per-paragraph
`w:contextualSpacing` collapse across consecutive same-style paragraphs without
collapsing across tables.
Tracked table layout reads `<w:cellMerge>` (`vMerge` and `vMergeOrig`) when
direct `<w:vMerge>` is absent and seeds mixed insert-plus-delete overflow
columns from `<w:tblGridChange>`. Legacy VML custom paths (`<v:shape path>`,
`<v:path v>`), `<v:polyline>`, `<v:curve>`, and `<v:arc>` lower into
DrawingML `<a:custGeom>` geometry so fills, strokes, dashes, arrowheads, and
transforms share the DrawingML path pipeline. Horizontal paragraphs with non-default `w:pPr/w:textAlignment` (`top`,
`center`, `bottom`) vertically align smaller runs within mixed-size line boxes.
DrawingML `<a:effectLst><a:outerShdw>` metadata is parsed in `rdocx-oxml`,
propagated onto anchored, inline, and grouped shapes as `Effect::OuterShadow`
(on an outer unflipped `Transform::IDENTITY` wrapper when the shape is rotated
or flipped), and rasterized into Flate-compressed RGB+`/SMask` PDF XObjects
alongside `Effect::GaussianRectShadow` before child painting. Numbering marker tabs (`ST_LvlSuffix::Tab`) resolve
explicit `w:tab w:val="num"` and `w:val="list"` stops in place of the implicit
hanging-indent stop only when `w:compat/w:doNotUseIndentAsNumberingTabStop` is
enabled, while modern documents use the hanging indent and exclude list stops
from ordinary body tabs, wrapped lines, and unnumbered paragraphs. Paragraph
property merging treats `w:ind` logical `start`/`end` and physical
`left`/`right` attributes as coupled pairs (preferring `start`/`end` when both
appear on the same element) and merges `w:pBdr` edge by edge. Floating tables
compute `vertAnchor="page"` wrap height against their true page-bottom bound
and flowed tables clear overlapping floating tables and non-`none` page wraps
(including lookahead wraps) on every row of a multi-row table. Rotated anchored
drawings with non-`none` wrapping compute their keep-out rectangle from the
center-preserving rotated axis-aligned bounding box (dropping unrotated tight
wrap polygons when rotated). In compatibility modes 15 and above, rotated
inline pictures and shapes expand their inline item box to their rotated
axis-aligned bounding box and center the rotated graphic inside that box, while
legacy compatibility modes below 15 retain unrotated `wp:extent` inline boxes.
Unsplit vertical merge spans propagate an explicit closing `<w:bottom>` border
from their last continuing row onto the origin cell during page chunk
resolution without disturbing page-split overrides.
Framed paragraphs honor `w:suppressOverlap` by settling below colliding frames
and floating tables without leaking `wrap="none"` frames into flowed-table
clearance, body `w:framePr w:dropCap="drop|margin"` frames wrap following text
beside drop caps or place margin drop caps in the left margin, section
`w:vAlign` (`center` and `bottom`) pins to the top on pages carrying footnotes,
SmartArt drawings (`dgm:relIds` resolving through `dsp:dataModelExt` to
`word/diagrams/drawing*.xml` `dsp:spTree`) render their pre-computed shapes and
DrawingML text through the grouped-shape pipeline, `w:rPr/w:fitText` scales
contiguous runs to their declared width via `horizontal_scale`, and
`w:tcPr/w:tcFitText` compresses overflowing cell text via `horizontal_scale`
without stretching short text.

Word SmartArt cache selection uses the physical story relationship
scope at layout. A main-story relationship ID can equal a header's
diagram cache ID and resolve to an entirely different part. Resolving
one owner never supplies a cached group to a different owner. For a
qualified authored template, the explicit child canvas and Word drawing
extent scale the cached shapes through the existing grouped-shape route.
Native Word can reflow its live diagram for a different aspect ratio.
The deterministic cache rendering and live layout have separate controls.

In direct body, header and footer paragraphs, a Basic Block List selected
by the inline drawing's qualified `r:lo` receives three points of space
before and after its cached canvas. Its logical advance includes both
spaces. The physical owner's layout relationship qualifies the program.
The cached canvas keeps its declared dimensions. Table cells, anchored
drawings and other diagram layouts use their existing placement rules.

An explicitly downscaled Word cache with simple rectangular labels
measures the complete lines in the selected rendering font and fits
their text and insets to the displayed shape frames with one shared
scale. The cached markup remains available for exact round-trip. Ordinary
Word groups keep their existing text layout.

Resolve note pictures and static embedded previews through the same
physical footnote or endnote relationship scope used for charts and
diagrams. The body may use an equal relationship ID for different
media. Image measurement and page paint use the same owner.

Inline rich text-box glyphs resolve through the exact selected drawing
and physical story owner. A text-box source path is distinct from its
containing body, header, footer or note paragraph. The inline owner
does not occupy an anchored drawing's source slot.

An inline image in a text box follows the same content origin and insets
as the surrounding text. The text-box frame translates the image once
inside its existing marked-content wrapper. This route retains the source
description and leaves the nested image's PDF structure ID unset.

Test every namespace named by a drawing Choice's Requires attribute
against the live branch scope, using the decoded namespace URI.
Unsupported URI bindings leave modeled legacy fallback available
while both source branches remain intact.
Decorative DrawingML retains its existing visible paint. It is projected
as a PDF artifact even when its document property also carries a retained
description.

Contiguous on-page table chunks (flowed, floating, nested, and header/footer
tables) paint in three passes: all cell shadings first, then deduplicated
orthogonal borders resolved by ECMA-376 section 17.4.39 precedence (band width,
style rank, darker color) with equal- or higher-priority horizontal endpoints
extended by adjacent vertical half-widths to close corners cleanly and diagonal
cell borders beneath text, and finally per-row cell content preserving
repeated-header form scoping. Paragraph shading emits inside line rendering
across body, split, table-cell, frame, header/footer, footnote, and textbox
stories, bridges the vertical spacing gap between consecutive identically
shaded paragraphs, and aligns horizontally to inner `w:pBdr` left and right
edges when present. Run highlights paint at glyph-band height clamped to the
line box rather than stretching across proportional inter-line leading,
strikethrough and double-strikethrough read OpenType `OS/2` strikeout metrics
when present, and contiguous horizontal line decorations coalesce on non-form
lines without shifting text element provenance indices. Visible painted table, paragraph, and page borders clamp to the ECMA-376
section 17.18.23 minimum of `0.25 pt` (`sz = 2`), matching character borders,
while table row layout bands and ECMA-376 section 17.4.39 conflict priority
retain the raw `sz / 8.0` width (`0.125 pt` for `w:sz="1"`). When
`word/document.xml` declares `<w:background>`, Word's internal background anchor
appends an empty `Normal`-styled paragraph to every active header story and
synthesizes a single-spaced default header paragraph ahead of it when an active
section header slot has no authored part. Legacy `compatibilityMode < 15`
documents honor `w:compat/w:splitPgBreakAndParaMark` by preserving the trailing
empty line on the page opened by `<w:br w:type="page"/>`,
`w:compat/w:allowSpaceOfSameStyleInTable` disables `w:contextualSpacing`
collapse inside table cells, and margin-anchored floating tables without
explicit `w:tblpX` or `w:tblpXSpec` overhang by `-first.margin_left` only under
legacy table positioning (`compatibilityMode < 15`). In tracked view, deleted
table rows neither enter repeating `w:tblHeader` groups nor close the leading
header-row prefix, and overflowing `vMerge` origin cell blocks split cleanly
into continuation cells across page breaks. Header VML watermark projection
tracks `<w:del>` and `<w:moveFrom>` nesting so deleted watermarks are omitted in
accepted view, while rendered deleted header and footer anchored drawings retain
their authored wrap geometry in inline-revisions tracked view. Rotated
`wrapTight` and `wrapThrough` anchored drawings transform their normalized
`wrapPolygon` into the rotated wrap box, textbox rendering paints drawings
anchored to textbox paragraphs, VML textboxes populate `CT_TextBodyPr` from
`<v:textbox>` `inset` (defaulting to `7.2 pt` horizontal and `3.6 pt`
vertical), `mso-fit-shape-to-text`, `v-text-anchor`, and `mso-wrap-style:none`
while closed VML shapes without `filled="f"` or `fillcolor="none"` default to
opaque white fill, and system-font Word mode leaves quoted CSS
font-family lists to Word's native fallback. Footnotes and endnotes apply
paragraph `space_before`/`space_after` gaps both between paragraphs inside a
note and between consecutive notes on the same page, and forward document media
so inline images inside notes render. Continuous section breaks that
change non-mirrored horizontal or vertical margins stay on the current page by
updating the active track to the new section's left margin and content width,
multi-section documents honor an empty opening section margin carrier across
more than two sections, and trailing empty continuous section-break carrier
paragraphs after body content take zero extra height when geometry changes
across both eager and lazy pagination paths. EMF and WMF rasterization handles `ETO_GLYPH_INDEX` (guarded
by font-family match and glyph bounds, with `ETO_PDY` vertical offsets),
`EMR_SMALLTEXTOUT`, `META_PATBLT`, `EMR_SETDIBITSTODEVICE` (including banded
scanlines), `EMR_TRANSPARENTBLT`, and DIB or monochrome pattern brush average
color fallback. OfficeMath modeling and layout cover `m:func`, `m:bar`,
`m:eqArr`, `m:box`, `m:groupChr`, `m:phant`, and `m:borderBox` alongside the
existing expression vocabulary. Paragraph-relative `WrapType::TopAndBottom`
anchors on non-empty pages push their owning paragraph to the next page when
they overflow the vertical limit (`body_bottom` under `compatibilityMode >= 15`,
`page_height` under legacy modes) while fitting on a fresh page, and
`compatibilityMode >= 15` `keepNext` chains clear paragraph-relative
`WrapType::TopAndBottom` keep-out bands before subsequent chain blocks. An empty
trailing numbering `ListTab` with no following non-whitespace content stays on
its line instead of wrapping onto a blank second line. Consecutive non-floating
inline tables with matching `w:bidiVisual` direction merge during pagination so
leading `w:tblHeader` rows repeat across continuation pages of trailing merged
tables (while non-leading `w:tblHeader` rows on trailing tables do not repeat),
`w:keepNext` chains across adjacent table seams, interior table seams collapse
to `insideH` while each constituent table keeps its own horizontal indent and
table borders, and floating `w:tblpPr` tables never merge with inline tables.
For non-list left tabs whose stop falls before the right margin in Word mode,
when the tab plus its immediately following non-space segment overflows a
non-empty line, line breaking wraps before the tab so the tab resolves on the
next line, and when an overlong token overflows after a single leading non-list
left tab on an otherwise empty line, Word mode character-wraps the token right
after the tab. DrawingML theme, color-transform, fill, line and outer-shadow
percentage parsers accept both Transitional integer thousandths and ISO/IEC
29500-1 Strict `%`-suffixed decimal percentages so Strict `theme1.xml` parts
preserve their authored fonts and format schemes. A numbered or bulleted
paragraph whose marker and text already painted before a trailing
`<w:br w:type="page"/>` suppresses its empty post-break sentinel line when
`splitPgBreakAndParaMark` is disabled, matching Word while leaving break-only
list paragraphs untouched. Un-languaged Han coverage fallbacks under Latin
fonts prefer Office CJK faces (`Microsoft JhengHei` for sans, `MS Mincho` for
serif) ahead of macOS `Hiragino Sans` and `Songti SC` while leaving
deterministic bundled `Noto Sans SC` unchanged. In system-font mode,
substituted Google and web sans families (`Roboto` using macOS Word `hhea`
`1.171875 em`, `Source Sans Pro`, `Source Sans 3`, `Poppins`, `Lato`,
`Open Sans`, and `DM Sans`,
including weight-stripped variants) attach calibrated SFNT `WordLineUnits`
scaled to the substitute face's `units_per_em` without altering horizontal
glyph advances, own-face metrics, caller or embedded faces, or deterministic
rendering. Unfonted `docDefaults/rPr` comment-body text resolves to `Times New
Roman` ahead of `theme.minor_font`, matching body paragraph implicit Latin
precedence while keeping `theme.minor_font` and `Aptos` fallbacks when
`docDefaults/rPr` is absent. `<w:linkStyles/>` without `<w:attachedTemplate>`
refreshes `Normal` directly (`12 pt`, `8 pt` after, `1.15` auto line spacing)
without overwriting `docDefaults`, so un-based custom styles retain authored
document defaults and table-style paragraph properties while `Normal` retains
style precedence. `keepNext` chains entering an inline `<w:tblHeader/>` table
price the header prefix together with the first body row (or its valid opening
split fragment) and skip floating tables. Margin-anchored floating tables
(`vertAnchor="margin"` without vertical `tblpYSpec` alignment) extend to
`max(body_bottom, page_height - footer_distance)` rather than clamping at
`body_bottom`, while vertically aligned margin floats stay within `body_bottom`,
and single-row floating tables whose row carries exact height (`clip_content`)
or rotated cells remain indivisible so bottom-margin pull-up applies. Auto-fit
`deferred_spans` width deficits distribute proportionally to each spanned
column's pre-mutation natural maximum width (falling back to equal shares only
when spanned maxima sum to zero) so wide banner headers do not inflate narrow
columns. `ST_RelativeFromV::Paragraph` floating anchors resolve at
pre-`space_before` `cursor_y` while `ST_RelativeFromV::Line` anchors keep their
text-line origin, and line 0 of a body paragraph clearing a side-wrapping
floating table (`tblpPr`) or drawing (`wrapSquare`) preserves `space_before`
below the cleared obstacle's `keep_out_bottom()` without falsely unioning
finished narrow obstacles in the `space_before` band with active line-0
obstacles. `Hiragino Mincho ProN` and `Mincho` family names map to TrueType CJK
serif fallbacks (`Yu Mincho`, `MS Mincho`, `Songti SC`, `STSong`) compatible
with `/FontFile2` embedding, and `MS Mincho` and `Yu Mincho` participate in
`BROAD_COVERAGE_FAMILIES`. DrawingML `<wp:anchor>` parses and serializes
`@layoutInCell` (`1`/`true` -> `true`, `0`/`false` or omitted in XML -> `false`,
while programmatic `CT_Anchor::background` initializes `true` to preserve
serialized `layoutInCell="1"`): inside table cells, `layoutInCell="1"` resolves `Page`
and `LeftMargin` horizontally against cell bounds, `Margin` and `Column`
horizontally against cell text bounds, `Page`/`Margin`/`TopMargin` vertically
against cell text top, and keeps header/footer cell wraps scoped to the cell,
while `layoutInCell="0"` resolves horizontal anchors and vertical page/margin
anchors against `page_geometry`, vertical `Paragraph` anchors against cell row
top, and allows header/footer cell wrapping anchors to clear outer header and
body flow. Legacy VML projection shares `<v:shapetype>` defaults across sibling
`<w:pict>` slots in the same run and treats `_x0000_t75` without explicit fill
as unfilled, image admission accepts sniffed supported image formats even when
declared with a non-`image/*` MIME type, and `oxml-pdf` decodes Windows BMP
(`ImageDecodeRoute::Bmp`), relaxes GIF frame-consistency checks, and falls back
to an EMF+ (`EMR_COMMENT` `EMF+`) player when GDI EMF records draw nothing.
DrawingML group shapes (`<wpg:wgp>` and `<wpc:wpc>`) unwrap `<mc:AlternateContent>`
child wrappers, `parse_alternate_content_admitted` resolves nested
`<mc:AlternateContent>` and DrawingML `<mc:Fallback><w:drawing>` branches while
leaving VML `<mc:Fallback><w:pict>` to legacy projection, `<wp:anchor simplePos="1">`
resolves `<wp:simplePos x y/>` as page offsets, and `wp14` percentage position
and relative sizing (`pctPosHOffset`, `pctPosVOffset`, `sizeRelH`, `sizeRelV`
when `pct > 0`) resolve against the active reference frame. Floating tables
extend legacy first-cell left-margin overhang to omitted and `text` horizontal
anchors, admit nested cell floating tables with `horzAnchor="margin"` alongside
`vertAnchor="text"`, re-resolve horizontal position on continuation pages, and
honor row `keep_with_next` chains when splitting across pages. DrawingML
`<a:pattFill>` blends foreground and background colors with premultiplied alpha
by OOXML pattern coverage when no solid, gradient, or image fill is present,
DrawingML canvas groups (`<wpc:wpc>`) parse `<wpc:bg>`, `<wpc:whole>`, and
`<wps:cxnSp>` / `<a:cxnSp>` connectors, Word comment markup bands swap
`margin_right` to `margin_left` on even displayed pages when `mirror_margins`
is enabled, centers scaled comment pages inside the macOS printable area
(`origin_y = (page.height - page.height * scale) / 2.0 - 0.48`), renders
balloon cards as rounded rectangles (`r = 6.0 * scale`), activates the markup
margin and `"Inserted Cells"` balloons for `<w:cellIns>` alongside `<w:cellDel>`,
and nested-table splits test repeated header height against continuation-page
height and rebase unreached `header_row_indices` onto the continuation fragment.
OMML equations inside `<w:ins>`, `<w:del>`, `<w:moveFrom>`, and `<w:moveTo>`
project in document order (decorated with revision color and underline or
strikethrough in Tracked view and filtered in Accepted view), revision
projection preserves inner `<w:hyperlink>` targets. Direct OMML children of
inline `<w:sdtContent>` project at their content positions while retaining
their raw XML for serialization.
`suppresses_trailing_page_break_sentinel` admits
first-fragment anchored paragraphs when every anchor precedes the page break,
`Underline::Double` starts closer to the baseline (`ul_y - 0.08 * font_size`).
Its stroke width is `font_size / 24`. Its centre separation follows the
small-font correction through 12 points and the qualified large-font rule
at 24 and 36 points.
In system-font mode, `Stencil Std` prefers `Impact` ahead of `Stencil`
when the requested face is unavailable, and `Public Sans` prefers `Arial`
ahead of `Carlito`.
