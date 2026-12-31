# 02, Scope and non-goals

This document decides whether something is in v1. `03-architecture.md` decides
which crate owns it.

## The shape of v1

One release, containing:

1. The `oxml-*` infrastructure extracted from rdocx, with rdocx migrated onto it
   and released as 0.3.0.
2. `rpptx` at feature parity with `python-pptx`, including charts.
3. PDF and PNG rendering of slides.
4. Rust crates, CLIs, WASM modules and Python wheels for both rdocx and rpptx.

There are no partial-feature interim releases. This was a deliberate choice and
its cost is recorded in `00-vision.md`.

## In scope for rpptx v1

### Presentation and slides

| Capability | Notes |
|---|---|
| `Presentation::new / open / from_bytes / save / to_bytes` | `new()` uses a bundled template |
| Slide collection, iteration, indexing, lookup by id | |
| `add_slide(layout)`, atomic `add_slide_at(layout, position)` | Synthesises placeholders, does not deep-copy |
| `remove_slide`, `move_slide`, `duplicate_slide` | Beyond python-pptx |
| Slide size get and set | |
| Slide masters and layouts, layout lookup by name | Read |
| Core, app and custom properties | Shared with rdocx via `oxml-core` |
| Notes slides | Read and write |
| Notes-master and handout-master header and footer settings | Native Rust read and write |
| Ordered presentation sections and slide membership | Native Rust read and write |
| Modern comments, authors and threaded replies | Native Rust read and write. Legacy comments remain opaque |
| Slide background, follow-master-background | |
| Hidden slides | Skipped when rendering, preserved on save |
| Modern package classes | Native Rust reads, preserves, inspects, and output-selects PPTX, PPTM, POTX, POTM, PPSX, and PPSM. Binary `.ppt` remains out of scope |
| OLE, ActiveX, and VBA executable payloads | Native Rust relationship-owned inventory, byte-exact extraction and replacement, and ownership-aware removal. Payloads remain opaque and are never executed. OLE renders from its stored preview image |
| OpenDocument Presentation interchange | Native Rust bounded read and deterministic write for slides, ordinary rectangles and text boxes, tables, embedded images, and speaker notes. Other safe content is reported through stable diagnostics |
| HTML slide content import | Native Rust bounded import of HTML5 documents and fragments into editable slides, explicitly positioned shapes, formatted text, tables, caller-supplied images, and links. Browser layout, scripting, fetching, and unsupported CSS remain diagnostic |
| Semantic presentation text export | Rust, Python and CLI HTML and Markdown preserve source reading order, titles, nested text, tables, picture descriptions and resources. Notes and hidden-slide filtering are explicit options. Export preserves source packages and owners and does not promise pixel layout parity |
| PDF page content import | Native Rust bounded import into either one preserved full-slide graphic per page or an editable subset of text, raster images, paths, and URI links. Unsupported operators and font substitutions remain diagnostic |

### Shapes

| Capability | Notes |
|---|---|
| `add_textbox`, `add_picture`, `add_table`, `add_shape`, `add_connector`, `add_group_shape` | |
| Shape id, name, type, rotation | |
| Position and size, with placeholder inheritance | `Option`-returning plus an `effective_bounds` accessor |
| Fill, line, shadow | Fill and line full. Shadow is the outer shadow, read and written, and python-pptx `inherit` |
| Adjustment values, `a:avLst` | |
| Click actions and hyperlinks | Shape and run internal slide targets with checked relationship ownership |
| Placeholders by index and by type | |
| Picture crop and intrinsic size | Via `oxml-media`, including same-owner picture-placeholder crop-to-fill insertion |
| Image deduplication by content hash on insert | |
| SmartArt inspection, bounded node-text editing, and native rendering for six pinned layouts | Data, layout, style, colour, cached drawing, and relationship ownership are typed. The exact pinned list, hierarchy, cycle, relationship, matrix, and pyramid resources lower through the shared DrawingML engines. Unsupported algorithms and unmodelled XML remain preserved |

Shapes expose title, alternative text, decorative state and direct flips across
ordinary shapes, pictures, graphic frames, groups and connectors. Checked
selection operations group, ungroup, align and distribute existing physical
owners, and glued connectors address actual target connection sites. Grouped
geometry follows supported affine composition. Unsupported composition refuses
atomically instead of dropping opaque members or changing selected owners.

### Text

| Capability | Notes |
|---|---|
| Text frame, paragraphs, runs, line breaks | |
| Alignment, level, line spacing, space before and after | |
| Font: bold, italic, underline, strike, size, name, colour, caps, language | All and small caps, plus a live direct highlight colour format |
| Bullets: character, auto-number, none, size percent, colour | python-pptx has no bullet API. This is beyond parity |
| Margins, vertical anchor, word wrap, auto-size | |
| Nine-level list style inheritance | |

### Tables

Rows, columns, cells, cell text and text frames, cell fill and margins,
`merge` and `split`, merge-origin and span queries, and the banding flags.

A cell's direct vertical anchor belongs to `a:tcPr`, independently of its
text-frame `a:bodyPr` anchor. Layout uses the selected cell anchor when present.
Absent direct cell anchoring retains the existing body-properties projection.

### Charts

`add_chart` with bar, line, pie, scatter, area, doughnut and radar plots.
Series, categories, axes, gridlines, legend, data labels and number formats.
Each chart writes its own part, its relationship, and an embedded workbook.

### Rendering

Preset and custom geometry, solid, gradient, pattern and picture fills, lines
with dash, cap, join and arrowheads, rotation, flips and nested groups, the full
inheritance chain, shape text with anchoring, insets, wrap, bullets and stored
autofit, tables, connectors, hyperlinks, slide-number fields and backgrounds.

### Distribution

`rpptx` and `rdocx` as crates, `rpptx-cli` and `rdocx-cli`, `rpptx-wasm` and a
rewritten `rdocx-wasm`, and `rdocx-py` and `rpptx-py` wheels on PyPI.

### Bounded PresentationML nesting

Recognized groups and compatibility owners share a nesting limit of32.
Recognized timing nodes use the same limit, with their list and common-node
wrappers excluded from the count. The first owner counts as1. Valid inputs
at32 remain readable and renderable, with supported authoring routes checked.
Depth33 returns a named
checked error before descent or publication. Opaque foreign XML remains source,
not another modeled owner or timing condition.

### Checked PowerPoint XML access

PowerPoint exposes checked XML reads and replacement for paragraph, regular
run, table, cell, shape, text body, slide, layout and master owners. Shape XML
keeps the captured sp, pic, grpSp, cxnSp or graphicFrame kind. Replacement does
not import relationships or convert shape kinds. Regular runs do not become
fields or breaks. Unsupported table-to-chart transitions refuse atomically.
Opaque source survives supported edits. This bounded escape surface is not a
full XSD validator or a generic mutable XML object model.

## Explicitly not in v1

Each of these is **preserved verbatim on round-trip**. Nothing in this list
causes data loss, only reduced fidelity when rendering.

| Area | v1 behaviour |
|---|---|
| Animations and unsupported transitions, `p:timing` | Preserved, irrelevant to static rendering. Common transition authoring is bounded to none, fade, push, wipe, split, cover, uncover, cut and zoom |
| Unsupported SmartArt algorithms and unmodelled `dgm:` content | Preserved. Rendering uses the drawing fallback part, else its cached picture, else its bounding box. The six exact pinned native layouts are handled before this fallback |
| OLE objects, ActiveX | Preserved, rendered as the stored preview image |
| Video and audio | Preserved, rendered as the poster frame |
| 3-D, `a:scene3d` and `a:sp3d` | Preserved, rendered flat |
| Blur on shadows, glow, reflection, soft edges | Shadow renders as a hard offset silhouette. The rest are dropped |
| WordArt text warp, `a:prstTxWarp` | Rendered as plain unwarped text |
| EMF and WMF images | Outline placeholder. Writing an EMF interpreter is out of scope |
| `eaVert` upright stacked CJK | Falls back to rotated vertical text |
| `mongolianVert` upright stacking | Falls back to rotated vertical-270 text |
| `wordArtVert` and `wordArtVertRtl` glyph stacking | Fall back to rotated vertical and vertical-270 text respectively |
| Gradient stop alpha | Stop colour composited, alpha dropped |
| Justified text inside shapes | Treated as left-aligned |
| Table cell text autofit | Not attempted |
| Legacy comments, ink, `p:contentPart` | Preserved |

Every one of these records a diagnostic, surfaced by `rpptx inspect --json` and
by the render API, so a user can tell approximation from fidelity.

## Non-goals, permanently

**`oxml-sml` is not a spreadsheet library.** It writes chart workbooks and
merges explicitly formula-owned chart cells in qualified embedded worksheets.
Unrelated sheets, entries and styles remain preserved. Unsupported formulas
or unowned populated-cell collisions refuse replacement. This bounded chart
operation is not a foundation for an `rxlsx` and must not grow into one without
a separate decision.

**Drop-in `python-docx` and `python-pptx` compatibility is not promised.** Those
libraries' real-world surface is inseparable from lxml, and a large fraction of
production code reaches through `._p`, `._r` and `qn()`. Source compatibility
is bounded to the completed public binding surface. The rdocx gate pins the
seventeen executable python-docx 1.2.0 documentation examples that fit the S33
API to stable tagged sources. Sixteen change only their import namespace. The
Quickstart held-row example re-fetches the row through the public document path
before its second cell assignment because the first structural text replacement
intentionally stales every pre-write handle under strict global revision.
Touching a private lxml-shaped attribute raises a clear error naming the
equivalent, rather than failing five frames away.

**Not a PowerPoint clone.** The renderer targets business decks built from
stock or corporate templates. Decks that lean on 3-D, heavy effects or WordArt
will render legibly but not faithfully, and will say so.

## Beyond v1

v1 shipped. This section records what changed after it, and it is the only place
a v1 non-goal may be superseded. A non-goal not named here still stands.

The shape of the roadmap is in `14-development-backlog.md`, M14 through M24. The
principle behind it: v1 proved the model and the renderer can live in one
codebase, which is the thing no other library in Python or Rust has. Everything
after v1 leans on that rather than away from it.

Modern Transitional OfficeMath is part of the post-v1 Word authoring surface.
Native Rust callers can inspect, mutate, and author inline and display
equations through the normalized Word model. Legacy Equation Editor, OLE, and
pre-OOXML equation payloads remain opaque under the permanent legacy-format
boundary.

The native Rust Word facade inventories relationship-owned OLE objects,
ActiveX controls, and VBA projects without decoding or executing their
payloads. Callers can extract and replace exact bytes or remove one validated
owner while shared targets and unrelated producer content survive. Package and
VBA signature evidence is either retained as explicitly invalidated evidence or
removed through an explicit mutation policy. Python, WASM, CLI, binary `.doc`,
payload decoding, and execution remain outside this surface.

Native Rust callers can also import and export the supported normalized
equation subset as Presentation MathML or LaTeX. Lossy format and OfficeMath
properties remain visible through ordered diagnostics. Python, WASM, CLI,
legacy equation formats, and a second conversion model remain outside this
surface.

M23 makes from-scratch business-document generation a tested native Rust
surface. Its completion gate starts from `Document::new()`, uses only public
`rdocx` APIs, and reproduces the required structure and rendering of five
private reference documents without a base template or raw XML injection. The
private corpus is evidence, not distributable product data. F-240 may reshape
the provisional story plan when its property-level audit finds an uncovered
gap.

M24 extends that result to a complete modern DOCX authoring matrix. It covers
modeled paragraph, run, table, section, story, field, numbering, form,
collaboration, drawing, package-extension, accessibility, conformance,
determinism, resource-limit, and binding surfaces. Complete means that every
in-scope modeled capability is publicly authorable or is explicitly classified
as preservation-only or a permanent non-goal. It does not promise execution of
VBA, ActiveX, embedded applications, proprietary cloud services, or unknown
future producer extensions.

## Modern DOCX capability matrix
Citations and bibliography have a partial native Rust authoring and update
surface. Source metadata covers seventeen kinds, sixteen contributor roles
and twelve style identities. Formatting is narrower. The measured APA grammar
covers 210 of 223 ordinary dense locale configurations without claiming every
sparse, plural, corporate or source-script combination. The other eleven
bibliography styles admit lean numeric1033 Book inputs with Author-only
contributors, a small property set, one person and nonempty ASCII values.
Citation formatting has separate locale, kind and modifier boundaries.
Recognized unfinished branches refuse the whole cache refresh atomically.
Noncatalogue paths retain caches with diagnostics. Non-ASCII collection ordering
refuses rather than approximates Word. The remaining full catalogue contract
belongs to F-X192 in S95. Dedicated Python and WASM bibliography APIs are not
part of this native boundary.


This is the closed authoring contract for M23 and M24. Each row is one public
capability or property family. `Y` means the operation is complete today. `P`
means only part of the family is modeled or public. `PV` means input is retained
without a modeled authoring surface. `N` means unsupported, `NA` means the
operation does not apply, and `B` means the binding deliberately exposes only a
narrower boundary. Determinism is `NA` for encrypted bytes because fresh
cryptographic randomness is required. Story placement uses `body`, `related`,
`all`, `package`, or `NA`. Layout and render use `Y`, `P`, `N`, or `NA` with the
same meanings.

An owner is required for every `partial` or `unsupported` row. A
`preserve-only` or `permanent-non-goal` row is closed by its evidence instead.
Public OXML types do not count as facade authoring. Save and reopen means that
modeled state returns through the public `Document` surface, not merely that raw
bytes remain in the ZIP package.

Python Word formatting exposes direct optional font modes, caps, strike,
hidden text, script font names, language and RTL, with checked signed character
spacing. Paragraph formatting includes ordered tab stops, borders, shading,
outline level and bidi. Document defaults, nine extended style arguments,
checked list-item factories, instance start overrides and checklist levels
have public binding surfaces. These remain narrower than the complete native
style and numbering package models. Their capability rows retain `B` for that
boundary, including source-preserved properties without a paint projection.
Positioned paragraph frames and unimplemented special run effects retain their
existing layout boundaries. Google Docs import remains best effort.

| Capability ID | Family | Capability or property | Create | Read | Mutate | Remove | Save-reopen | Story | Layout | Render | Determinism | Native | Python | WASM | CLI | Classification | Evidence | Owner |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| DOCX-001 | package | DOCX open, save, and byte serialization | Y | Y | Y | NA | Y | package | Y | Y | Y | Y | Y | Y | Y | complete | implementation:`crates/rdocx/src/document.rs:1955` | - |
| DOCX-002 | package | bounded and encrypted package input and output | Y | Y | Y | NA | Y | package | Y | Y | NA | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs:1962` | - |
| DOCX-003 | package | blank Word-compatible package profiles | Y | Y | Y | NA | Y | package | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs:2057` | - |
| DOCX-004 | package | DOCM, DOTX, and DOTM identity and output selection | Y | Y | Y | NA | Y | package | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs:2064` | - |
| DOCX-005 | properties | core document properties | Y | Y | Y | Y | Y | package | NA | NA | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs` | - |
| DOCX-006 | properties | application and custom properties | Y | Y | Y | Y | Y | package | NA | NA | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs` | - |
| DOCX-007 | properties | document variables, compatibility facts, and defaults | Y | Y | Y | Y | Y | package | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx-oxml/src/settings.rs`,test:`crates/rdocx/tests/integration_test.rs` | - |
| DOCX-008 | conformance | public and private authoring conformance gate | Y | Y | NA | NA | Y | all | Y | Y | Y | Y | B | B | Y | complete | implementation:`scripts/docx_authoring_conformance.py:388` | - |
| DOCX-009 | theme-font | themes and theme selection | Y | Y | Y | NA | Y | package | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs` | - |
| DOCX-010 | theme-font | font table and licensed embedded fonts | Y | Y | Y | Y | Y | package | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs` | - |
| DOCX-011 | styles | paragraph, character, and table style graphs | Y | Y | Y | Y | Y | package | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs` | - |
| DOCX-012 | numbering | numbering level and instance package model | Y | Y | Y | Y | Y | package | NA | NA | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs` | - |
| DOCX-013 | numbering | style-linked counters, restarts, TOC, and REF | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs`,implementation:`crates/rdocx-layout/src/style_resolver.rs`,implementation:`crates/rdocx/src/field.rs` | - |
| DOCX-014 | package | deterministic identifiers across owned parts | Y | Y | Y | NA | Y | package | NA | NA | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs` | - |
| DOCX-015 | sections | ordered section lookup, insertion, mutation, and removal | Y | Y | Y | Y | Y | body | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs:12553` | - |
| DOCX-016 | sections | M23 page geometry and ordinary section properties | Y | Y | Y | NA | Y | body | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs`,implementation:`crates/rdocx-oxml/src/document.rs`,implementation:`crates/rdocx-layout/src/engine.rs` | - |
| DOCX-017 | stories | per-section default, first, and even headers and footers | Y | Y | Y | Y | Y | related | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs`,test:`crates/rdocx/tests/regression_test.rs` | - |
| DOCX-018 | stories | common content location and traversal | NA | Y | Y | NA | Y | all | NA | NA | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs` | - |
| DOCX-019 | stories | arbitrary insert, move, clone, and remove | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs` | - |
| DOCX-020 | package | part-scoped images, links, and relationships | Y | Y | Y | Y | Y | all | NA | NA | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs` | - |
| DOCX-021 | stories | transactional cross-document fragment import | Y | Y | Y | NA | Y | body | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs`,test:`crates/rdocx/tests/regression_test.rs` | - |
| DOCX-022 | tables | M23 table properties, grids, widths, borders, and layout mode | Y | Y | Y | NA | Y | body | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/table.rs:43`,test:`crates/rdocx/tests/integration_test.rs:6633` | - |
| DOCX-023 | tables | M23 row and cell height, merge, margins, borders, and flow | Y | Y | Y | NA | Y | body | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/table.rs:75`,test:`crates/rdocx/tests/integration_test.rs:6989` | - |
| DOCX-024 | tables | container measurement and equal-height layout | Y | Y | Y | NA | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs`,test:`crates/rdocx/tests/integration_test.rs` | - |
| DOCX-025 | run | ordered text, tabs, breaks, fields, and drawings | Y | Y | Y | Y | Y | body | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/run.rs:272`,implementation:`crates/rdocx-layout/src/paginator.rs:2119`,test:`crates/rdocx/tests/regression_test.rs:12440` | - |
| DOCX-026 | stories | rich HTML fragments in arbitrary containers | Y | NA | Y | NA | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/html.rs`,test:`crates/rdocx/tests/integration_test.rs` | - |
| DOCX-027 | drawing | M23 pictures, text boxes, and watermarks | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs`,test:`crates/rdocx/tests/integration_test.rs` | - |
| DOCX-028 | fields | M23 pagination fields and private corpus gate | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/field.rs:872`,test:`crates/rdocx/tests/regression_test.rs:7754`,test:`crates/rdocx/tests/integration_test.rs:2768` | - |
| DOCX-029 | paragraph | ordinary text, alignment, spacing, indentation, and pagination | Y | Y | Y | Y | Y | body | Y | Y | Y | Y | Y | B | B | complete | implementation:`crates/rdocx/src/paragraph.rs:279` | - |
| DOCX-030 | paragraph | borders, shading, tabs, frames, direction, and mark properties | Y | Y | Y | Y | Y | body | P | P | P | Y | B | B | B | partial | implementation:`crates/rdocx/src/paragraph.rs:1583`,boundary:positioned frame placement is the remaining layout work and stays with F-264 | F-311 |
| DOCX-031 | run | fonts, emphasis, color, language, and ordinary inline content | Y | Y | Y | Y | Y | body | Y | Y | Y | Y | Y | B | B | complete | implementation:`crates/rdocx/src/run.rs:367` | - |
| DOCX-032 | run | theme fonts, complex script, effects, symbols, and special content | Y | Y | Y | Y | Y | body | P | P | P | Y | B | B | B | partial | implementation:`crates/rdocx-oxml/src/run_properties.rs`,implementation:`crates/rdocx/src/run.rs`,boundary:outline, shadow, emboss, imprint, character border, kerning, and fitText have no render projection yet and stay with F-265 | F-312 |
| DOCX-033 | paragraph | bidirectional, East Asian, vertical, ruby, and phonetic text | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx-oxml/src/ruby.rs`,implementation:`crates/rdocx-oxml/src/run_properties.rs`,implementation:`crates/rdocx-oxml/src/document.rs`,implementation:`crates/rdocx-layout/src/engine.rs`,implementation:`crates/rdocx-layout/src/table.rs`,test:`crates/rdocx/tests/integration_test.rs`,boundary:the bundled Hebrew and Korean and Japanese faces are deterministic subsets of an approved fixture repertoire rather than full families so text outside it still falls back,boundary:upright stacked vertical East Asian text renders as rotated text and records the diagnostic the shape path already documents,boundary:shaping does not cross a `w:r` boundary so one word split across two runs loses its joining forms,boundary:a vertical section fills one band so its column tracks are dropped and the fact is recorded,boundary:`w:kinsoku` and `w:wordWrap` and `w:topLinePunct` are modeled and publicly authorable and their default behaviour is what the UAX#14 line breaker already does,boundary:`w:overflowPunct` and `w:autoSpaceDE` and `w:autoSpaceDN` are modeled and publicly authorable and their default hanging punctuation and inter-script spacing are not applied | - |
| DOCX-034 | tables | table styles and conditional formatting | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx-oxml/src/styles.rs`,implementation:`crates/rdocx-layout/src/table.rs`,test:`crates/rdocx/tests/integration_test.rs`,test:`crates/rdocx/tests/regression_test.rs` | - |
| DOCX-035 | tables | floating, bidirectional, autofit, and advanced table layout | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx-oxml/src/table.rs`,implementation:`crates/rdocx/src/table.rs`,implementation:`crates/rdocx-layout/src/table.rs`,implementation:`crates/rdocx-layout/src/paginator.rs`,test:`crates/rdocx/tests/integration_test.rs`,test:`crates/rdocx/tests/regression_test.rs` | - |
| DOCX-036 | sections | borders, columns, line numbers, book fold, and note policy | Y | Y | Y | Y | Y | body | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx-oxml/src/document.rs`,implementation:`crates/rdocx/src/document.rs`,implementation:`crates/rdocx-layout/src/paginator.rs`,test:`crates/rdocx/tests/integration_test.rs` | - |
| DOCX-037 | properties | complete settings and web settings authoring | Y | Y | Y | Y | Y | package | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx-oxml/src/web_settings.rs`,test:`crates/rdocx/tests/integration_test.rs` | - |
| DOCX-038 | stories | uniform rich header and footer editing | Y | Y | Y | Y | Y | related | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs`,implementation:`crates/rdocx/src/comments.rs`,test:`crates/rdocx/tests/regression_test.rs:453` | - |
| DOCX-039 | stories | rich footnotes | Y | Y | Y | Y | Y | related | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs`,implementation:`crates/rdocx-layout/src/engine.rs`,test:`crates/rdocx/tests/integration_test.rs`,test:`crates/rdocx/tests/regression_test.rs` | - |
| DOCX-040 | stories | rich endnotes | Y | Y | Y | Y | Y | related | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs`,implementation:`crates/rdocx/src/comments.rs`,test:`crates/rdocx/tests/integration_test.rs`,test:`crates/rdocx/tests/regression_test.rs` | - |
| DOCX-041 | stories | note separators, markers, numbering, and restart policy | Y | Y | Y | Y | Y | related | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx-oxml/src/settings.rs`,implementation:`crates/rdocx/src/document.rs`,implementation:`crates/rdocx-layout/src/notes.rs`,implementation:`crates/rdocx-layout/src/paginator.rs`,test:`crates/rdocx/tests/integration_test.rs`,boundary:the pinned Word for Mac build ignores beneathText even with a section override while native layout applies it | - |
| DOCX-042 | stories | bookmarks, paired ranges, and annotations | Y | Y | Y | Y | Y | all | NA | NA | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/comments.rs`,implementation:`crates/rdocx/src/document.rs`,implementation:`crates/rdocx/src/revision.rs`,test:`crates/rdocx/tests/integration_test.rs`,test:`crates/rdocx/tests/regression_test.rs`,boundary:modern comment metadata and checked paired revision move ranges are implemented and S99 qualification and the F-292 waiver are recorded in AS_BUILT | - |
| DOCX-043 | stories | complete fragment dependency and conflict policy | Y | Y | Y | NA | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs`,implementation:`crates/rdocx/src/field.rs`,test:`crates/rdocx/tests/regression_test.rs`,boundary:block fragment boundaries only and opaque companions preserved without new decoding or rendering | - |
| DOCX-044 | stories | glossary and building-block creation and insertion | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/building_block.rs`,test:`crates/rdocx/tests/regression_test.rs`,boundary:native modeled glossary lifecycle and existing control placeholder binding with block content insertion and opaque companions preserved through fragment closure | - |
| DOCX-045 | fields | simple and complex field builder | Y | Y | Y | Y | Y | all | NA | NA | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/run.rs`,implementation:`crates/rdocx-oxml/src/text.rs`,test:`crates/rdocx/tests/regression_test.rs`,boundary:checked native field construction and stored-cache round trips, rendering and execution assessed by separate field capabilities | - |
| DOCX-046 | fields | page and section field materialization across modeled stories | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/field.rs:905`,test:`crates/rdocx/tests/regression_test.rs:48489`,test:`crates/rdocx/tests/regression_test.rs:49967`,policy:opaque/unplaced/locked source caches retained,policy:H/F PAGE/NUMPAGES literal caches preserved | - |
| DOCX-047 | fields | captions, sequences, and complete cross-references | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/field.rs`,implementation:`crates/rdocx-layout/src/engine.rs`,test:`crates/rdocx/tests/regression_test.rs`,boundary:accepted physical source ownership and captured context policy with ambiguous or unsupported graphs retained diagnostically | - |
| DOCX-048 | fields | indexes, tables of figures, and authorities | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/field.rs`,test:`crates/rdocx/tests/regression_test.rs`,boundary:captured en-US ASCII collation and supported source grammar with other locales and sort keys retained diagnostically,policy:one post-insertion deterministic target snapshot and atomic publication | - |
| DOCX-049 | fields | citations and bibliography | P | P | P | P | P | all | P | P | P | P | B | B | B | partial | implementation:`crates/rdocx/src/bibliography.rs`,test:`crates/rdocx/tests/regression_test.rs`,boundary:native Rust source authoring and measured formatting admissions with 210-of-223 dense APA configurations and lean en-US Book branches for other styles,policy:unfinished standard updates refuse atomically and noncatalogue caches retain diagnostics | F-X192 |
| DOCX-050 | fields | numbering-aware navigation fields | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/field.rs`,implementation:`crates/rdocx-layout/src/style_resolver.rs`,test:`crates/rdocx/tests/regression_test.rs`,test:`crates/rdocx/src/document.rs`,boundary:source-qualified supported navigation with shared evaluator/render numbering policy and ambiguous or unplaced sources retained diagnostically | - |
| DOCX-051 | stories | stable container-wide template grammar | Y | NA | Y | NA | Y | all | Y | Y | Y | Y | Y | B | B | complete | implementation:`crates/rdocx/src/template.rs`,test:`crates/rdocx/src/document.rs`,boundary:explicit grammar1 and legacy compatibility across supported physical owners with empty implicit scopes and unsupported dependency closure refused atomically | - |
| DOCX-052 | forms | content control creation and lifecycle | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | Y | B | B | complete | implementation:`crates/rdocx/src/content_control.rs`,test:`crates/rdocx/tests/integration_test.rs`,test:`crates/rdocx-py/tests/test_core.py`,boundary:rich and plain shells only, and checkbox, date, picture, combo, drop-down, group, repeating, citation, equation, bibliography, and document-part kinds stay with DOCX-053,boundary:Python keeps a frozen snapshot and exposes checked location-based move and clone,boundary:WASM and CLI gain no creation method,boundary:layout and render use the existing content-control projection | - |
| DOCX-053 | forms | rich, repeating, and typed content controls | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | Y | B | B | complete | implementation:`crates/rdocx/src/content_control.rs`,test:`crates/rdocx/tests/integration_test.rs`,test:`crates/rdocx-py/tests/test_core.py`,test:external native Word16.114(26101123) replacement and equivalent repetition with pinned input hashes,boundary:Q24 intentionally clones the first item and refuses last-item removal rather than native addressed-item clone and whole-section deletion,boundary:citation, equation, bibliography, and document-part kinds stay refused,boundary:Python exposes the payload constructors and the two methods,boundary:WASM and CLI gain no method,boundary:layout and render keep the existing content walk | - |
| DOCX-054 | forms | custom XML stores and two-way data binding | Y | Y | Y | NA | Y | package | NA | NA | Y | Y | Y | B | B | complete | implementation:`crates/rdocx/src/content_control.rs`,implementation:`crates/rdocx/src/bibliography.rs`,test:`crates/rdocx/tests/integration_test.rs`,test:`crates/rdocx-py/tests/test_core.py`,boundary:schema URIs are stored and not fetched,boundary:the binding path stays the existing absolute child-path subset,boundary:WASM and CLI gain no method,boundary:store removal is outside this additive authoring surface and is not claimed,boundary:custom XML is package data with no independent layout or render projection | - |
| DOCX-055 | forms | legacy text, checkbox, and drop-down field creation | Y | Y | Y | NA | Y | all | Y | Y | Y | Y | Y | B | B | complete | implementation:`crates/rdocx-oxml/src/text.rs`,implementation:`crates/rdocx/src/field.rs`,implementation:`crates/rdocx-py/src/document.rs`,test:`crates/rdocx/tests/integration_test.rs`,test:`crates/rdocx-py/tests/test_core.py`,test:`crates/rdocx-oxml/src/text.rs`,boundary:removal is outside this additive authoring surface and is not claimed,boundary:format and calculation settings are stored and the library does not evaluate them,boundary:one own-bookmarked imported FORMTEXT TextInput may retain one complex ordinary TIME or DATE or formula leaf in either its result or one direct instruction argument while other nesting stays opaque,boundary:Word A6 qualification and full sprint checks stay pending,boundary:Native Y is the bounded Rust facade and is not authentic Word parity,boundary:WASM and CLI gain no authoring method | - |
| DOCX-056 | forms | high-level modern form composition | Y | Y | Y | NA | Y | all | Y | Y | Y | Y | Y | B | B | complete | implementation:`crates/rdocx/src/content_control.rs`,implementation:`crates/rdocx/src/document.rs`,implementation:`crates/rdocx/src/field.rs`,implementation:`crates/rdocx-py/src/document.rs`,test:`crates/rdocx/tests/integration_test.rs`,test:`crates/rdocx-py/tests/test_core.py`,boundary:transient caller rules are not a document schema or a form builder,boundary:the library does not enforce required rules inside Word,boundary:no password derivation and no custom validator engine,boundary:WASM and CLI gain no new form method,boundary:Native Y is the bounded Rust facade and is not authentic Word parity,boundary:native Word A7 and full sprint qualification stay pending and are not a native parity pass,boundary:permission and protection binding is form composition only,boundary:layout and render use the existing bounded content projection | - |
| DOCX-057 | forms | mail-merge package and data-source authoring | Y | Y | Y | Y | Y | package | NA | NA | Y | Y | Y | B | B | complete | implementation:`crates/rdocx/src/field.rs`,implementation:`crates/rdocx-py/src/document.rs`,test:`crates/rdocx/tests/integration_test.rs`,test:`crates/rdocx-py/tests/test_core.py`,boundary:offline versioned rdocx table plus Word metadata,boundary:no connector retrieval and no new merge engine,boundary:no Word-native embedded data source,boundary:Native Y is the bounded Rust facade and is not Word interop | - |
| DOCX-058 | collaboration | tracked insertion and deletion | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs:61882`,implementation:`crates/rdocx/src/revision.rs`,test:`crates/rdocx/tests/regression_test.rs:436801`,boundary:checked text and structural edits in admitted story owners include reversible full-grid insertion,boundary:unsupported topology or unprovable source custody refuses before publication,boundary:Python structural payloads use checked same-document handles,boundary:native Word normalizes some auto-fit and nested grids as recorded in the F-291 plan | - |
| DOCX-059 | collaboration | property revisions and move ranges | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/document.rs`,implementation:`crates/rdocx/src/revision.rs`,implementation:`crates/rdocx-py/src/document.rs`,test:`crates/rdocx/tests/regression_test.rs`,test:`crates/rdocx-py/tests/test_core.py`,boundary:checked property snapshots cover paragraph, run, table, row, cell, numbering, and section owners and paired inline and whole-paragraph moves stay within one checked physical story,boundary:Python property copies read same-document checked handles and the user waived the final F-292 Word and Open XML SDK checks for S99 | - |
| DOCX-060 | collaboration | comments, replies, people, and modern metadata | Y | Y | Y | Y | Y | all | NA | NA | Y | Y | Y | B | B | complete | implementation:`crates/rdocx/src/comments.rs`,test:`crates/rdocx/tests/regression_test.rs`,test:`crates/rdocx-py/tests/test_core.py`,boundary:imported anchors retained and new direct anchors restricted to supported Word owners,boundary:Word may normalize reply date precision and remove synthetic people entries on save | - |
| DOCX-061 | collaboration | permission ranges and protection composition | Y | Y | Y | Y | Y | all | NA | NA | Y | Y | Y | B | B | complete | implementation:`crates/rdocx/src/document.rs`,test:`crates/rdocx/tests/regression_test.rs`,test:`crates/rdocx-py/tests/test_core.py`,boundary:checked principal and range metadata within supported Word editing modes,boundary:Word read-only and forms opening controls are recorded in the F-294 plan | - |
| DOCX-062 | collaboration | comparison as complete tracked revisions | Y | Y | Y | NA | Y | all | Y | Y | Y | Y | Y | B | Y | complete | implementation:`crates/rdocx/src/comparison.rs`,test:`crates/rdocx/tests/regression_test.rs`,test:`crates/rdocx-py/tests/test_core.py`,boundary:qualified same-topology property histories and modern comment graphs preserve both resolved views,boundary:strict width-only change retains a reversible table replacement,boundary:Word retained the edited thread in the mixed rejection control while rdocx recovered the original thread | - |
| DOCX-063 | collaboration | deterministic identity and time policy | Y | Y | Y | NA | Y | all | Y | Y | Y | Y | Y | B | B | complete | implementation:`crates/rdocx/src/document.rs`,test:`crates/rdocx/tests/regression_test.rs`,test:`crates/rdocx-py/tests/test_core.py`,boundary:explicit context supplies the bounded ordinary comment comparison field and core metadata surfaces,boundary:signing-specific qualification is outside the approved S99 scope | - |
| DOCX-064 | drawing | picture anchors, wrapping, crop, transforms, and effects | Y | Y | Y | NA | Y | all | Y | Y | Y | Y | Y | Y | B | complete | implementation:`crates/rdocx/src/document.rs`,implementation:`crates/rdocx-layout/src/engine.rs`,test:`crates/rdocx/tests/regression_test.rs`,test:`crates/rdocx-py/tests/test_core.py`,test:`crates/rdocx-wasm/src/lib.rs`,boundary:additive styled picture writing at checked supported run boundaries and existing picture inspection and resizing,boundary:dedicated appearance removal is outside this authoring API,boundary:Word verified the authored picture settings and qualified page and paragraph placement,boundary:installed binding checks passed,boundary:F-X595 owns exact table-cell and overlap renderer parity | - |
| DOCX-065 | drawing | checked insertion of shapes, text boxes, groups, and connectors | Y | Y | NA | NA | Y | all | Y | Y | Y | Y | Y | Y | B | complete | implementation:`crates/rdocx/src/document.rs`,implementation:`crates/rdocx-layout/src/engine.rs`,test:`crates/rdocx/tests/regression_test.rs`,test:`crates/rdocx-py/tests/test_core.py`,test:`crates/rdocx-wasm/src/lib.rs`,boundary:typed additive insertion at supported story run boundaries outside comments,boundary:connector targets are sibling shapes and editing and removal are outside the insertion API,boundary:qualified native shape and text box controls and installed binding checks passed | - |
| DOCX-066 | drawing | checked compatibility writing for Word drawings and watermarks | Y | Y | Y | NA | Y | all | Y | Y | Y | Y | Y | Y | B | complete | implementation:`crates/rdocx/src/document.rs`,implementation:`crates/rdocx-oxml/src/drawing.rs`,test:`crates/rdocx/tests/regression_test.rs`,test:`crates/rdocx-py/tests/test_core.py`,test:`crates/rdocx-wasm/src/lib.rs`,boundary:paired SVG and PNG in the owning story and modeled rectangle and text box fallback edits,boundary:paired text and PNG image watermarks use their dedicated header APIs,boundary:qualified native compatibility rendering and installed binding checks passed | - |
| DOCX-067 | drawing | checked Word chart insertion and scoped data and appearance editing | Y | Y | Y | NA | Y | all | Y | Y | Y | Y | Y | Y | B | complete | implementation:`crates/rdocx/src/document.rs`,implementation:`crates/oxml-chart/src/lib.rs`,implementation:`crates/rdocx-layout/src/engine.rs`,test:`crates/rdocx/tests/regression_test.rs`,test:`crates/rdocx-py/tests/test_core.py`,test:`crates/rdocx-wasm/src/lib.rs`,boundary:checked chart placement and editing with owner-local workbook and cache isolation outside comments,boundary:chart removal is outside this authoring API,boundary:qualified native chart and workbook controls and installed binding checks passed | - |
| DOCX-068 | drawing | checked Word SmartArt authoring, node edits and cache rendering | Y | Y | Y | NA | Y | all | Y | Y | Y | Y | Y | Y | B | complete | implementation:`crates/oxml-drawing/src/diagram.rs`,implementation:`crates/rdocx/src/document.rs`,implementation:`crates/rdocx-layout/src/engine.rs`,test:`crates/rdocx/tests/regression_test.rs`,test:`crates/rdocx-py/tests/test_core.py`,test:`crates/rdocx-wasm/src/lib.rs`,boundary:checked list templates use five physical owner relationships and a qualified editable cache,boundary:unsupported diagram programs remain available for read and preservation,boundary:diagram removal and comment authoring are outside this API,boundary:qualified native Word diagram controls and installed binding checks passed | - |
| DOCX-069 | drawing | checked inert Word attachments, icons, and alternative-format blocks | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | Y | Y | B | complete | implementation:`crates/rdocx/src/document.rs`,implementation:`crates/rdocx/src/embedded.rs`,test:`crates/rdocx/tests/regression_test.rs`,test:`crates/rdocx-py/tests/test_core.py`,test:`crates/rdocx-wasm/src/lib.rs`,boundary:internal XLSX attachment with optional PNG preview and passive link metadata,boundary:bounded UTF-8 text and HTML stored at supported direct story-block boundaries,boundary:alternative-format import is performed by the consuming application,boundary:qualified native attachment origin and import controls and installed binding checks passed | - |
| DOCX-070 | drawing | composed layout for supported Word drawings and embedded content | NA | Y | NA | NA | Y | all | P | P | Y | Y | Y | Y | B | partial | implementation:`crates/rdocx-layout/src/engine.rs`,test:`crates/rdocx/tests/regression_test.rs`,boundary:F-303 verified source ownership, stacking, accessibility and deterministic rendering for the composed fixture across Rust and installed bindings,boundary:F-X595 owns the remaining Word table-cell and overlap placement cases | F-X595 |
| DOCX-071 | extensions | typed safe custom-part and relationship facade | N | P | N | N | PV | package | NA | NA | N | P | B | B | B | unsupported | boundary:F-304 | F-304 |
| DOCX-072 | extensions | templates, web extensions, task panes, and web settings | N | P | N | N | PV | package | NA | NA | N | P | B | B | B | unsupported | boundary:F-305 | F-305 |
| DOCX-073 | extensions | attach opaque VBA, ActiveX, OLE, and custom UI payloads | N | Y | P | Y | Y | package | NA | P | P | P | B | B | B | partial | implementation:`crates/rdocx/src/embedded.rs:44` | F-306 |
| DOCX-074 | accessibility | complete authoring and structural audit | P | P | P | P | P | all | P | P | P | P | B | B | B | partial | implementation:`crates/rdocx/src/document.rs:6895` | F-307 |
| DOCX-075 | conformance | stable modeled, preserved, unsupported, and lossy diagnostics | P | P | NA | NA | NA | all | P | P | P | P | B | B | P | partial | implementation:`crates/rdocx/src/document.rs:112` | F-308 |
| DOCX-076 | conformance | Strict and Transitional validation and repair-free output | P | P | NA | NA | P | package | P | P | P | P | B | B | P | partial | boundary:F-309 | F-309 |
| DOCX-077 | operations | byte determinism, resource limits, cancellation, and stability | P | P | P | P | P | all | Y | Y | P | P | P | P | P | partial | boundary:F-310 | F-310 |
| DOCX-078 | operations | native, Python, WASM, and CLI capability classification | P | Y | NA | NA | NA | all | NA | NA | P | P | P | P | P | partial | boundary:F-310 | F-310 |
| DOCX-079 | run | Transitional OfficeMath authoring and conversion | Y | Y | Y | Y | Y | all | Y | Y | Y | Y | B | B | B | complete | implementation:`crates/rdocx/src/math.rs:39` | - |
| DOCX-080 | package | unknown unmodeled safe producer XML | N | PV | N | N | PV | all | P | P | Y | PV | B | B | B | preserve-only | boundary:`docs/hld/03-architecture.md` preservation contract | - |
| DOCX-081 | extensions | unknown future producer extensions | N | PV | N | N | PV | package | NA | NA | Y | PV | B | B | B | preserve-only | boundary:`docs/hld/04-opc-and-packaging.md` loss-free retention | - |
| DOCX-082 | package | binary DOC, Word 2003 XML, and pre-OOXML payloads | N | N | N | N | N | NA | N | N | NA | N | N | N | N | permanent-non-goal | non-goal:legacy format engine | - |
| DOCX-083 | extensions | VBA, ActiveX, OLE, add-in, and embedded application execution | N | N | N | N | N | NA | N | N | NA | N | N | N | N | permanent-non-goal | non-goal:executable payload execution | - |
| DOCX-084 | operations | proprietary cloud services and hosted collaboration | N | N | N | N | N | NA | N | N | NA | N | N | N | N | permanent-non-goal | non-goal:hosted service execution | - |
| DOCX-085 | drawing | exact 3-D, heavy effects, and proprietary WordArt rendering | N | PV | N | N | PV | all | P | N | Y | PV | B | B | B | permanent-non-goal | non-goal:Word rendering clone | - |

The public facade and modeled-property audit covers the `rdocx` exports, the
WordprocessingML paragraph, run, table, section, settings, styles, numbering,
fields, comments, revisions, content-control, drawing, and OfficeMath models,
the package relationship owners, layout and render entry points, and the native,
Python, WASM, and CLI surfaces. The audit found no capability that requires a
second document model or an additional story beyond F-243 through F-310.

Word HTML import is available through Rust, Python and CLI. Bounded CommonMark
import includes GitHub tables and strikethrough, explicit pictures, nested lists,
quotes and code blocks. An optional Word template retains its style and related
story graphs while replacing its main body. Unsupported constructs produce
diagnostics. Browser layout, scripts and network fetching remain outside scope.

Bounded MHTML import and export is part of the post-v1 native Word interchange
surface. It carries the supported document structure, contained PNG and JPEG
resources, safe links, and ordered loss diagnostics through the existing Word
model. Conversion never fetches a network or filesystem resource. Binary
`.doc`, executable web content, unrestricted MIME processing, and new Python,
WASM, or CLI entry points remain outside this scope.

Modern Word package identity and Flat OPC interchange are also native Rust
surfaces. `Document` reads, preserves, inspects, and output-selects DOCX, DOCM,
DOTX, and DOTM from the exact main-part content type. Flat OPC import is bounded
and strict, and export preserves relationship-owned executable and opaque
payloads without executing them. Binary `.doc` and new Python, WASM, or CLI
entry points remain outside this scope.

Modern OOXML legacy form fields and glossary entries are part of the post-v1
native Word surface. Native Rust callers can inventory supported form fields
across internal Word stories, update their typed values, and author, classify, update, insert and remove
AutoText, building-block and placeholder entries. Binary `.doc` input, field execution,
implicit entry expansion and additional binding
surfaces remain outside this scope.

### Superseded

| v1 position | Superseded by | Why it changed |
|---|---|---|
| Charts are a PowerPoint capability | **M15** | `oxml-chart` now owns the format-neutral engine. `rpptx-chart` remains a deprecated compatibility shim |
| Animations, transitions, and `p:timing` are preserved but never executed | **M21** | The static renderer and corpus now provide the geometry, timing-independent frame state, and output backends needed to add bounded timeline execution without making it a prerequisite for ordinary slide rendering |
| Video and audio are preservation-only poster content | **M21** | The native package model edits embedded or linked media, and the additive media-aware timeline path returns poster or labelled fallback output with synchronized playback state while static rendering remains poster-only |

These entries are decisions, not corrections. The v1 positions were right when
they were written.

Bounded timeline execution is additive to ordinary presentation rendering.
Native callers select a slide-local elapsed time and click count, then receive
one deterministic page frame, the evaluated frame state, and ordered
diagnostics. Supported entrance, exit, emphasis, motion, transition, and
explicit-name morph cases execute without making timing a prerequisite for
static rendering. Unsupported or malformed timing stays visible through
diagnostics and does not acquire guessed behavior.

Audio and video editing is a package operation, not playback or decoding.
Native callers can inspect and atomically mutate media sources, poster images,
relationships, and bounded playback settings. Unknown safe payloads remain
extractable and diagnostic. Static rendering continues to use the poster.
The additive deterministic media timeline facade returns the ordinary timeline
frame with ordered audio and video playback states. A valid poster uses the
existing image path. An unresolved poster can become a deterministic labelled
fallback or a closed error according to explicit caller policy. Media payloads
remain outside renderer image input, and no codec is decoded.

Native callers can export explicit slide segments as deterministic animated
GIF or Motion JPEG AVI. Each segment declares its duration, fixed click count,
and optional outgoing transition slide. Sampling uses bounded integer
millisecond timestamps at a declared frame rate, reuses one prepared package,
resolver, and media context, and renders one opaque frame at a time. GIF loop
metadata and cumulative centisecond timing are explicit. AVI quality, frame
rate, dimensions, duration, chunks, and index are deterministic. Fixed frame,
pixel, and byte caps fail closed, and no system codec or subprocess is used.

### Conditional expansion

`oxml-sml` remains chart-workbook support rather than a spreadsheet library.
M19 may supersede that position only if F-184 finds a material gap still exists
in the Rust ecosystem at S103. A basic reader, writer, or formula evaluator is
not enough. The required gap is one loss-aware lifecycle covering advanced
editing, calculation, local pivot refresh, selected Power Query execution,
Office Scripts-compatible automation, and rendering. If a credible maintained
crate provides that boundary by then, M19 is archived rather than implemented.

### Still non-goals, and still permanent

- **Not a PowerPoint clone, and not a Word rendering clone.** The renderers
  target business documents. M24 completes the declared modern DOCX authoring
  matrix, but documents that lean on unsupported 3-D, heavy effects, or
  proprietary WordArt rendering remain diagnostic rather than falsely exact.
- **Drop-in `python-docx` and `python-pptx` compatibility is not promised.**
  Unchanged and for the unchanged reason: their real surface is inseparable from
  lxml.
- **EMF and WMF interpretation.** Still an outline placeholder. M18 adds
  formats, and this is not one of them.
- **Legacy binary Office formats.** Binary `.doc`, `.xls`, and `.ppt`, Word 2003
  XML, and equivalent pre-OOXML authoring surfaces are not scheduled. They do
  not share the OOXML package, model, preservation, or rendering foundations,
  and adding them would create separate legacy engines rather than deepen the
  current product.
- **Book-fold sheet imposition.** `w:bookFoldPrinting`,
  `w:bookFoldPrintingSheets` and `w:bookFoldRevPrinting` are authored, read and
  preserved, and they change nothing about the rendered document. Book fold
  arranges finished pages onto printer sheets at print time, and Word leaves
  the document's own page count and page geometry alone, so this workspace
  re-imposes nothing either. Round trip plus this statement is the complete
  answer, not a gap.
- **Universal Excel service compatibility.** If M19 proceeds, it executes
  worksheet and table-backed pivots, a declared Power Query M and connector
  subset, and an explicitly versioned Office Scripts-compatible API. It
  preserves and reports unsupported OLAP and Power Pivot execution, proprietary
  and tenant-bound connectors, custom functions, Python cells, VBA, XLM, and
  Microsoft-hosted storage or automation services without claiming to run them.

### WASM npm packaging boundary

`@tensorbee-io/rdocx-wasm` and `@tensorbee-io/rpptx-wasm` are built with
`wasm-pack --target web`, staged with a universal Node.js ESM entrypoint
(`node.mjs`) and conditional `exports`, optimised with pinned `wasm-opt`,
packed, validated, and Node smoke-tested on every pull request. Pull-request
CI remains an installation and validation gate only: its WASM job is asserted
to contain none of `npm publish`, `wasm-pack publish`, `npm login`,
`npm adduser`, `npm token`, `NODE_AUTH_TOKEN`, `NPM_TOKEN`, `--registry`,
`id-token:`, `git tag`, or `gh release`.

Both crates stay `publish = false` for crates.io and align their versions with
their Rust release families (`vX.Y.Z` for `rdocx-wasm` and `rpptx-vX.Y.Z` for
`rpptx-wasm`). Registry publication to npm occurs only through the reviewed
unified family release workflow (`wheels.yml`, `environment: npm`, OIDC
trusted publishing) triggered by `/release` after separate final approval.

### Deliberately not scheduled

Named so a reader knows they were considered rather than missed.

- **Legacy binary `.doc`, `.xls` and `.ppt`.** Each is a compound-file format
  with no relation to OOXML, and each would require a separate legacy engine.
  They remain excluded after the modern Office depth milestones complete.
- **A collaborative editing server.** Out of the shape of a library.

## The measurable bar

For a business deck built from a stock Office template, with title and content
slides, bullets, tables, images, theme colours and a gradient title bar, a
150 dpi PNG should be indistinguishable from PowerPoint's own export at a
glance: text baselines within about one point, shape edges exact, colours exact.

CI compares the pinned 50-deck corpus with LibreOffice's render and records at
least 0.95 SSIM on at least 80 percent of slides as a trend reference. The hard
automatic gate requires every slide to render without panic, missing output,
dimension mismatch, or a dropped bounded shape. LibreOffice is the CI oracle
only because PowerPoint is not scriptable on runners, so SSIM regressions are
review-required rather than automatic failures. A pinned native PowerPoint
representative review is the hard manual fidelity gate.


### Checked Word section and related-story authoring

Word exposes immutable section snapshots alongside live section handles. Live
handles address the six header and footer slots, rich paragraphs, runs, tables
and cells in the actual related owner. Notes support checked main-story run
boundaries and independent footnote and endnote policies. Section insertion
inherits resolved geometry without copying story relationships. Page colour,
per-edge borders and real DrawingML text or image watermarks are checked
authoring operations. Legacy VML compatibility remains a distinct path.

The authoring contract requires staged publication and preservation of unknown
source. Unsupported opaque routes refuse atomically. Google import is optional
evidence, with no compatibility guarantee. Native Office typeface substitution
is reported separately from the deterministic library font policy.

DrawingML text watermark authoring supports only opacity 0.5. Other text opacity requests return a named atomic unsupported error. Legacy VML text and DrawingML image opacity retain their separate contracts.

## PowerPoint Python parity

PowerPoint Python exposes direct run baseline, character spacing, language and
Latin, East Asian and complex-script faces, numbered bullets and independent
bullet attributes. Existing cell text frames and shared colour formats remain
the same owners. Shape, cell and slide fills support solid alpha, gradients,
patterns and owned picture relationships. Table style and banding, checked
core/application/custom properties, sections and media lifecycle are public.
Raster export returns per-slide PNG/JPEG or one multi-page TIFF. Notes and
handout PDF, PDF/A2b and PDF/A3b, and ordered ODP diagnostics use existing native
exporters. Google Slides import remains best effort.

## PowerPoint reusable branding

Master and layout shapes use the same concrete authoring provider as slides,
with image and hyperlink relationships on the actual owning part. Master and
layout backgrounds, direct master text styles and named theme colour/font slots
are editable. Layout lifecycle checks actual inbound package relationships.
Theme application accepts a selected PPTX or POTX master or one THMX theme,
imports supported selected dependencies atomically and preserves direct slide
content. Google Slides compatibility remains best effort.

Selected slide import and deck merge retain destination formatting by default.
Opt-in source formatting carries the checked source layout, master, theme and
required resource closure. Single-slide and selected or all-slide batch Python
operations expose checked insertion, source order, section blocks, jump maps
and explicit diagnostics. CLI selected import uses one-based ranges and
insertion, preserves caller order, and writes a separate atomic output while
protecting both inputs. Unsafe or ambiguous transfers refuse before
publication. These operations do not imply browser layout or arbitrary Office
object support beyond the admitted native graph.

## Native one-shot automation surfaces

Word CLI ordered literal/regex replacement, combined field-cache updates,
physical image inventory/extraction, core/custom metadata, tag-only fill and
accepted-main-body counts consume the native/Python common operations.
PowerPoint CLI slide lifecycle, exact speaker-note text/file updates, core
metadata, ordered replacement and read-only fit consume the presentation
facade. Fit includes admitted owner contexts and refuses mandatory unsupported
owners. Atomic editing and input-identity refusal apply to new commands.
External image inventory is metadata only and performs no network fetch.

## Word checked XML compatibility

Word paragraph, regular run, table, cell and section-property handles expose a
namespace-complete element.xml snapshot and checked element.replace_xml. This
is a concrete owner boundary, not a mutable lxml tree. Unsupported owner
profiles return named atomic refusals. General lxml compatibility remains
outside scope.

Bounded Python compatibility names delegate to their existing checked native
owners. Matching public fields do not grant a manually constructed snapshot
captured authority. Compatibility does not imply automatic owner refetch,
fuzzy option coercion or a mutable lxml object model. Unsupported operations
retain named atomic refusal and actionable causal errors.
