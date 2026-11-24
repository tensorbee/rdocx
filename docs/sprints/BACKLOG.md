# Backlog

Live status table for every F-ID. The detailed story descriptions
(acceptance gates, dependencies, sizes, test gates) live in
`docs/hld/14-development-backlog.md`. This file is the **execution-time
tracker** keyed by F-ID.

Statuses: `pending`, `in-progress`, `done`, `archived`.

Updated by `/complete-feature` (single-row updates) and `/sync-status`
(consistency audit). The counts inside the AUTOGEN sentinels are
regenerated, never hand-edited.

<!-- AUTOGEN:backlog-summary START -->
## Summary

| Milestone | F-IDs | Done | In Progress | Pending |
|-----------|-------|------|-------------|---------|
| M1, Preparation and safety net | 12 | 12 | 0 | 0 |
| M2, Shared infrastructure extraction | 10 | 10 | 0 | 0 |
| M3, Media | 6 | 6 | 0 | 0 |
| M4, Layout primitives | 8 | 8 | 0 | 0 |
| M5, PDF backend | 9 | 9 | 0 | 0 |
| M6, Shared publication and rdocx cutover | 6 | 6 | 0 | 0 |
| M7, DrawingML | 19 | 19 | 0 | 0 |
| M8, PresentationML | 14 | 14 | 0 | 0 |
| M9, Inheritance resolver | 8 | 8 | 0 | 0 |
| M10, Renderer | 20 | 20 | 0 | 0 |
| M11, Write API | 12 | 12 | 0 | 0 |
| M12, Charts | 12 | 12 | 0 | 0 |
| M13, Bindings and tooling | 18 | 18 | 0 | 0 |
| M14, Word collaboration layer | 9 | 9 | 0 | 0 |
| M15, Charts beyond PowerPoint | 4 | 4 | 0 | 0 |
| M16, Document automation | 10 | 10 | 0 | 0 |
| M17, Security and compliance | 7 | 7 | 0 | 0 |
| M18, Format breadth | 8 | 8 | 0 | 0 |
| M19, Advanced spreadsheets | 21 | 0 | 0 | 21 |
| M20, Fidelity at scale | 13 | 7 | 0 | 6 |
| M21, Presentation depth | 15 | 15 | 0 | 0 |
| M22, Word depth | 12 | 12 | 0 | 0 |
| M23, From-scratch business documents | 24 | 24 | 0 | 0 |
| M24, Modern DOCX authoring completeness | 54 | 32 | 0 | 22 |
| X, Cross-cutting | 420 | 341 | 36 | 39 |
| **Total** | **751** | **623** | **36** | **88** |
<!-- AUTOGEN:backlog-summary END -->

## All F-IDs

### M1, Preparation and safety net

<!-- AUTOGEN:backlog-M1 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-001 | Deterministic font mode                      | S01 | M | done |
| F-002 | rust-toolchain.toml                          | S01 | S | done |
| F-003 | Output-stability hash harness                | S01 | L | done |
| F-004 | Caladea licence and the false OFL claim      | S01 | S | done |
| F-005 | Fix the image counter                        | S01 | S | done |
| F-006 | Fix the JPEG standalone-marker walk          | S01 | S | done |
| F-007 | Resolve core properties through the rel      | S02 | S | done |
| F-008 | Non-consuming setter twins                   | S02 | M | done |
| F-009 | Cache the layout result                      | S02 | M | done |
| F-010 | Reserve crate names                          | S02 | S | done |
| F-011 | Pin unit truncation behaviour                | S02 | S | done |
| F-012 | Tag v0.4.1                                   | S02 | S | done |
<!-- AUTOGEN:backlog-M1 END -->

### M2, Shared infrastructure extraction

<!-- AUTOGEN:backlog-M2 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-013 | Create oxml-core                             | S03 | M | done |
| F-014 | New unit types                               | S03 | M | done |
| F-015 | rdocx-oxml becomes a facade                  | S32.2 | S | done |
| F-016 | Length re-export                             | S32.2 | S | done |
| F-017 | App and custom properties                    | S03 | M | done |
| F-018 | Create oxml-opc                              | S04 | M | done |
| F-019 | PresentationML relationship and content types| S04 | S | done |
| F-020 | oxml-opc reads a pptx                        | S04 | M | done |
| F-021 | Zip-slip hardening tests                     | S04 | S | done |
| F-022 | rdocx-opc deprecation shim                   | S32.2 | S | done |
<!-- AUTOGEN:backlog-M2 END -->

### M3, Media

<!-- AUTOGEN:backlog-M3 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-023 | oxml-media format sniffing                   | S05 | M | done |
| F-024 | Image probing and DPI                        | S05 | L | done |
| F-025 | MediaNamer                                   | S05 | S | done |
| F-026 | native_size with explicit DPI                | S05 | S | done |
| F-027 | rdocx adopts oxml-media                      | S32.2 | M | done |
| F-028 | add_picture_auto                             | S32.2 | S | done |
<!-- AUTOGEN:backlog-M3 END -->

### M4, Layout primitives

<!-- AUTOGEN:backlog-M4 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-029 | Create oxml-layout                           | S06 | M | done |
| F-030 | Decouple line.rs                             | S06 | L | done |
| F-031 | Transform                                    | S06 | M | done |
| F-032 | Path and PathCommand                         | S07 | M | done |
| F-033 | Paint and Stroke                             | S07 | M | done |
| F-034 | Path and Group arms                          | S07 | M | done |
| F-035 | The walk helper                              | S07 | S | done |
| F-036 | MediaId                                      | S07 | S | done |
<!-- AUTOGEN:backlog-M4 END -->

### M5, PDF backend

<!-- AUTOGEN:backlog-M5 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-037 | Create oxml-pdf                              | S08 | S | done |
| F-038 | Golden-PNG harness                           | S08 | M | done |
| F-039 | Global CTM flip                              | S08 | L | done |
| F-040 | Group rendering                              | S09 | M | done |
| F-041 | Path rendering                               | S09 | M | done |
| F-042 | Rewrite the three collection passes on walk  | S09 | M | done |
| F-044 | ExtGState alpha                              | S09 | S | done |
| F-043 | Gradient shading dictionaries                | S10 | L | done |
| F-045 | Rasteriser: groups, paths, gradients, dashes | S10 | L | done |
<!-- AUTOGEN:backlog-M5 END -->

### M6, Shared publication and rdocx cutover

<!-- AUTOGEN:backlog-M6 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-046 | rdocx layout and PDF cutover                 | S32.2 | M | done |
| F-047 | Packaging include and size gate              | S32.1 | M | done |
| F-048 | Automate split-family release preparation   | S32.1 | M | done |
| F-049 | Extend publish.yml to the extracted workspace| S32.1 | M | done |
| F-050 | CI matrix additions                          | S32.1 | S | done |
| F-051 | CHANGELOG and migration notes                | S32.2 | S | done |
<!-- AUTOGEN:backlog-M6 END -->

### M7, DrawingML

<!-- AUTOGEN:backlog-M7 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-052 | Create oxml-drawing and namespace constants  | S12 | S | done |
| F-053 | OrderedRawChildren                           | S12 | M | done |
| F-054 | Colour choices                               | S12 | M | done |
| F-055 | The colour transform stack                   | S12 | L | done |
| F-056 | Colour map resolution                        | S12 | M | done |
| F-057 | a:xfrm                                       | S13 | M | done |
| F-058 | Guide evaluator                              | S13 | L | done |
| F-059 | a:custGeom                                   | S13 | M | done |
| F-060 | Fills                                        | S13 | L | done |
| F-061 | Lines                                        | S14 | M | done |
| F-062 | Effects                                      | S14 | S | done |
| F-063 | Shape properties and style references        | S14 | M | done |
| F-064 | DrawingML text model                         | S14 | XL | done |
| F-064a | Text body properties and shell               | S14 | M | done |
| F-064b | Text paragraphs and runs                     | S14 | L | done |
| F-064c | Text bullets                                 | S14 | S | done |
| F-064d | Nine-level list styles                       | S14 | M | done |
| F-065 | Theme read and write                         | S15 | L | done |
| F-066 | The rdocx Theme adapter                      | S15 | S | done |
<!-- AUTOGEN:backlog-M7 END -->

### M8, PresentationML

<!-- AUTOGEN:backlog-M8 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-067 | Create rpptx-oxml and the corpus harness     | S16 | M | done |
| F-068 | presentation.xml                             | S16 | M | done |
| F-069 | Slide, layout and master parts               | S16 | L | done |
| F-070 | The shape tree                               | S16 | L | done |
| F-071 | Placeholders                                 | S17 | M | done |
| F-072 | Pictures                                     | S17 | M | done |
| F-073 | Graphic frames                               | S17 | M | done |
| F-074 | DrawingML tables                             | S17 | L | done |
| F-075 | Connectors                                   | S18 | S | done |
| F-076 | mc:AlternateContent                          | S18 | M | done |
| F-077 | Notes slides and notes master                | S18 | M | done |
| F-078 | relmap rewrite_rel_ids                       | S18 | M | done |
| F-079 | The rpptx read facade                        | S19 | L | done |
| F-080 | Modelled round-trip gate                     | S19 | M | done |
<!-- AUTOGEN:backlog-M8 END -->

### M9, Inheritance resolver

<!-- AUTOGEN:backlog-M9 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-081 | ResolveCtx skeleton and placeholder chain    | S20 | M | done |
| F-082 | Effective transform and body properties      | S20 | M | done |
| F-083 | The seven-step list style merge              | S20 | L | done |
| F-084 | Format scheme reference resolution           | S20 | M | done |
| F-085 | Typeface resolution                          | S20 | S | done |
| F-086 | Draw order and the flattener                 | S21 | L | done |
| F-087 | ResolvedSlide contract                       | S21 | M | done |
| F-088 | Visual differential tests                    | S21 | M | done |
<!-- AUTOGEN:backlog-M9 END -->

### M10, Renderer

<!-- AUTOGEN:backlog-M10 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-089 | Resolve the preset geometry licensing question | S22 | S | done |
| F-090 | Preset table generator                       | S22 | L | done |
| F-091 | Preset evaluation and fallback               | S22 | M | done |
| F-092 | rpptx-render skeleton and RenderInput        | S22 | M | done |
| F-093 | Shape geometry, fills and lines              | S23 | L | done |
| F-094 | Rotation, flips and groups                   | S23 | M | done |
| F-095 | Arrowheads                                   | S23 | S | done |
| F-096 | Pictures with crop and tile                  | S23 | M | done |
| F-097 | Backgrounds                                  | S23 | S | done |
| F-098 | Shape text layout                            | S24 | XL | done |
| F-098a | Text content box                             | S24 | M | done |
| F-098b | Paragraph inline resolution                  | S24 | L | done |
| F-098c | Line stacking                                | S24 | M | done |
| F-098d | Text anchoring                               | S24 | S | done |
| F-099 | Bullets                                      | S24 | M | done |
| F-100 | Autofit                                      | S24 | M | done |
| F-101 | Vertical text                                | S24 | S | done |
| F-102 | Table rendering                              | S25 | L | done |
| F-103 | Hyperlinks, fields and diagnostics           | S25 | M | done |
| F-104 | SSIM fidelity harness                        | S25 | L | done |
<!-- AUTOGEN:backlog-M10 END -->

### M11, Write API

<!-- AUTOGEN:backlog-M11 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-105 | Bundled default.pptx                         | S26 | M | done |
| F-106 | ShapeIdAllocator and MediaStore              | S26 | M | done |
| F-107 | add_slide                                    | S26 | L | done |
| F-108 | validate()                                   | S26 | M | done |
| F-109 | Shape mutation facade                        | S27 | L | done |
| F-110 | add_textbox, add_shape, add_connector, group | S27 | M | done |
| F-111 | add_picture                                  | S27 | M | done |
| F-112 | Text frame mutation                          | S27 | L | done |
| F-113 | Table facade                                 | S28 | L | done |
| F-114 | remove_slide, move_slide, duplicate_slide    | S28 | M | done |
| F-115 | Slide and presentation properties            | S28 | S | done |
| F-116 | Cross-viewer acceptance                      | S28 | M | done |
<!-- AUTOGEN:backlog-M11 END -->

### M12, Charts

<!-- AUTOGEN:backlog-M12 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-117 | oxml-sml workbook writer                     | S29 | L | done |
| F-118 | ChartML core types                           | S29 | L | done |
| F-119 | Series and data references                   | S29 | L | done |
| F-120 | Axes                                         | S30 | L | done |
| F-121 | Bar and line plots                           | S30 | M | done |
| F-122 | Pie, doughnut, area, scatter and radar plots | S30 | L | done |
| F-123 | Data labels and number formats               | S30 | M | done |
| F-124 | add_chart                                    | S31 | L | done |
| F-125 | Chart rendering: geometry                    | S31 | L | done |
| F-126 | Chart rendering: axes, gridlines and labels  | S31 | L | done |
| F-127 | Chart colour resolution                      | S32 | M | done |
| F-128 | Preserved chart fallback                     | S32 | S | done |
<!-- AUTOGEN:backlog-M12 END -->

### M13, Bindings and tooling

<!-- AUTOGEN:backlog-M13 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-129 | oxml-py-support                              | S33 | M | done |
| F-130 | rdocx-py core                                | S33 | L | done |
| F-131 | rdocx-py formatting and tables               | S33 | L | done |
| F-132 | Python enums, units and exceptions           | S33 | M | done |
| F-133 | rdocx-py rendering with allow_threads        | S33 | S | done |
| F-134 | Type stubs and py.typed                      | S34 | M | done |
| F-135 | python-docx parity suite                     | S34 | M | done |
| F-136 | rpptx-py                                     | S34 | L | done |
| F-137 | wheels.yml                                   | S34 | M | done |
| F-138 | PR-time Python job                           | S34 | S | done |
| F-139 | Rewrite rdocx-wasm                           | S35 | L | done |
| F-140 | wasm CI job                                  | S35 | S | done |
| F-141 | to_pdf in the browser                        | S35 | M | done |
| F-142 | rpptx-wasm                                   | S35 | M | done |
| F-143 | oxml-cli-support                             | S36 | S | done |
| F-144 | rpptx-cli                                    | S36 | L | done |
| F-145 | rpptx-cli thumbnail and outline              | S36 | M | done |
| F-146 | npm publication                              | S36 | S | done |
<!-- AUTOGEN:backlog-M13 END -->

### M14, Word collaboration layer

<!-- AUTOGEN:backlog-M14 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-147 | Comment model and part                       | S46  | M | done |
| F-148 | Comment API                                  | S46  | M | done |
| F-149 | Revision model                               | S47  | L | done |
| F-150 | Accept and reject revisions                  | S47  | L | done |
| F-151 | Revision display in the renderer             | S48  | M | done |
| F-152 | Content control model                        | S46  | L | done |
| F-153 | Content control binding                      | S46  | M | done |
| F-154 | Bookmarks and cross-references               | S46  | M | done |
| F-155 | Document protection                          | S48  | M | done |
<!-- AUTOGEN:backlog-M14 END -->

### M15, Charts beyond PowerPoint

<!-- AUTOGEN:backlog-M15 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-156 | Extract oxml-chart                           | S45  | L | done |
| F-157 | Word chart part and embedded workbook        | S45  | M | done |
| F-158 | Document::add_chart                          | S45  | M | done |
| F-159 | Chart rendering in the Word paginator        | S45  | M | done |
<!-- AUTOGEN:backlog-M15 END -->

### M16, Document automation

<!-- AUTOGEN:backlog-M16 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-160 | Field instruction parser                     | S49  | L | done |
| F-161 | Field evaluation engine                      | S49  | L | done |
| F-162 | Field update policy                          | S49  | M | done |
| F-203 | Reader compatibility corrections             | S49  | M | done |
| F-163 | Template syntax                              | S50  | L | done |
| F-164 | Loops and conditionals                       | S50  | L | done |
| F-165 | Repeating table rows and lists               | S50  | M | done |
| F-166 | Mail merge                                   | S51  | M | done |
| F-167 | Document comparison                          | S51  | L | done |
| F-168 | Watermarks                                   | S51  | S | done |
<!-- AUTOGEN:backlog-M16 END -->

### M17, Security and compliance

<!-- AUTOGEN:backlog-M17 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-169 | Agile encryption, read                       | S52  | L | done |
| F-170 | Agile encryption, write                      | S52  | M | done |
| F-171 | Digital signature verification               | S52  | L | done |
| F-172 | Digital signature creation                   | S53  | M | done |
| F-173 | Tagged PDF structure tree                    | S53  | L | done |
| F-174 | PDF/A conformance                            | S53  | M | done |
| F-175 | Redaction                                    | S53  | M | done |
<!-- AUTOGEN:backlog-M17 END -->

### M18, Format breadth

<!-- AUTOGEN:backlog-M18 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-176 | RTF reader                                   | S54  | L | done |
| F-177 | RTF writer                                   | S54  | M | done |
| F-178 | HTML import                                  | S55  | L | done |
| F-179 | ODT reader                                   | S55  | L | done |
| F-180 | ODT writer                                   | S56  | L | done |
| F-181 | EPUB export                                  | S56  | M | done |
| F-182 | SVG page export                              | S56  | M | done |
| F-183 | Image export options                         | S54  | S | done |
<!-- AUTOGEN:backlog-M18 END -->

### M19, Advanced spreadsheets

<!-- AUTOGEN:backlog-M19 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-184 | Advanced spreadsheet go or no-go             | S103 | S | pending |
| F-185 | Workbook and worksheet model                 | S103 | L | pending |
| F-186 | Shared strings, styles and number formats    | S104 | L | pending |
| F-187 | Reader                                       | S106 | L | pending |
| F-188 | Writer                                       | S106 | L | pending |
| F-189 | Formula parser                               | S104 | L | pending |
| F-190 | Calculation engine                           | S107 | L | pending |
| F-191 | Charts in spreadsheets                       | S107 | M | pending |
| F-192 | Conditional formatting and data validation   | S107 | M | pending |
| F-193 | Pivot cache and table model                  | S108 | L | pending |
| F-194 | Sheet rendering                              | S112 | L | pending |
| F-195 | rxlsx distribution                           | S112 | L | pending |
| F-204 | Spreadsheet corpus and compatibility matrix | S103 | M | pending |
| F-205 | Excel tables and structured references      | S104 | L | pending |
| F-206 | Advanced worksheet objects                  | S105 | L | pending |
| F-207 | Pivot recalculation engine                  | S108 | L | pending |
| F-208 | Slicers, pivot charts, and Data Model boundary | S108 | L | pending |
| F-209 | Power Query package and M language          | S109 | L | pending |
| F-210 | Power Query execution and connectors        | S110 | L | pending |
| F-211 | Office Scripts artifacts and ExcelScript surface | S111 | L | pending |
| F-212 | Sandboxed Office Scripts runtime            | S111 | L | pending |
<!-- AUTOGEN:backlog-M19 END -->

### M20, Fidelity at scale

<!-- AUTOGEN:backlog-M20 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-196 | Word corpus                                  | S57  | M | done |
| F-197 | Word SSIM harness                            | S57  | L | done |
| F-198 | Hyphenation                                  | S58  | L | done |
| F-199 | Complex script shaping                       | S58  | L | done |
| F-200 | Vertical and bidirectional text              | S58  | M | done |
| F-201 | Large document performance                   | S57  | L | done |
| F-202 | Incremental layout                           | S58  | L | done |
| F-313 | External Word benchmark reproduction loop    | S102 | S | pending |
| F-314 | Benchmark conversion failures and startup latency | S102 | M | pending |
| F-315 | Word tracked-change markup print view        | S102 | L | pending |
| F-316 | Word comment and revision balloon pane       | S102 | L | pending |
| F-317 | Benchmark pagination and layout fidelity wave | S102 | L | pending |
| F-318 | Benchmark release, adapter update and README badge | S102 | M | pending |
<!-- AUTOGEN:backlog-M20 END -->

### M21, Presentation depth

<!-- AUTOGEN:backlog-M21 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-213 | Animation and transition timing model       | S60 | L | done |
| F-214 | Timeline evaluation and transition rendering | S60 | L | done |
| F-215 | Audio and video package model                | S61 | L | done |
| F-216 | Media poster and playback rendering          | S61 | M | done |
| F-217 | Presentation collaboration and navigation model | S59 | L | done |
| F-218 | Embedded object and macro inventory          | S62 | L | done |
| F-219 | SmartArt typed model                         | S62 | L | done |
| F-220 | SmartArt layout and rendering                | S63 | L | done |
| F-221 | Presentation encryption and signatures      | S59 | M | done |
| F-222 | ODP read and write                           | S63 | L | done |
| F-223 | Modern presentation package variants        | S63 | M | done |
| F-224 | HTML slide content import                    | S64 | L | done |
| F-225 | PDF page content import                      | S64 | L | done |
| F-226 | Notes and handout export                     | S63 | M | done |
| F-227 | Animated GIF and video export                | S61 | L | done |
<!-- AUTOGEN:backlog-M21 END -->

### M22, Word depth

<!-- AUTOGEN:backlog-M22 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-228 | OfficeMath model and authoring               | S65 | L | done |
| F-229 | OfficeMath layout and PDF rendering          | S65 | M | done |
| F-230 | MathML and LaTeX conversion                  | S65 | M | done |
| F-231 | Extended field evaluation                    | S66 | L | done |
| F-232 | Dynamic table of contents rebuild            | S66 | L | done |
| F-233 | Advanced mail merge                          | S67 | L | done |
| F-234 | Full-story document comparison               | S67 | L | done |
| F-235 | Comparison granularity and ignore policy     | S67 | M | done |
| F-236 | Embedded object and macro inventory          | S68 | L | done |
| F-237 | Forms, glossary, and building blocks         | S68 | L | done |
| F-238 | Flat OPC and modern Word package variants    | S69 | M | done |
| F-239 | MHTML import and export                      | S69 | M | done |
<!-- AUTOGEN:backlog-M22 END -->

### M23, From-scratch business documents

<!-- AUTOGEN:backlog-M23 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-240 | Modern DOCX completeness audit and private corpus matrix | S70 | L | done |
| F-241 | Public authoring conformance harness | S70 | L | done |
| F-242 | Root README product and capability overview | S70 | M | done |
| F-243 | Word-compatible fresh package profiles | S71 | L | done |
| F-244 | Corpus settings and document properties | S71 | L | done |
| F-245 | Corpus themes, font tables, and embedded fonts | S71 | L | done |
| F-246 | Corpus style authoring | S71 | L | done |
| F-247 | Complete numbering level and instance model | S71 | L | done |
| F-248 | Style-linked numbering, counters, TOC, and REF | S71 | L | done |
| F-249 | Deterministic package identifier allocation | S71 | M | done |
| F-250 | Ordered mutable section facade | S72 | L | done |
| F-251 | Complete section and page geometry | S72 | L | done |
| F-252 | Rich per-section headers and footers | S72 | L | done |
| F-253 | Container-neutral story editing | S72 | L | done |
| F-254 | Generic insert, move, clone, and remove operations | S72 | L | done |
| F-255 | Part-scoped assets, links, and relationships | S72 | M | done |
| F-256 | Transactional cross-document fragment import | S72 | L | done |
| F-257 | Complete M23 table authoring | S73 | L | done |
| F-258 | Complete M23 row and cell authoring | S73 | L | done |
| F-259 | Container measurement and equal-height layout | S73 | M | done |
| F-260 | Ordered run content authoring | S73 | L | done |
| F-261 | Rich HTML fragments in arbitrary containers | S73 | L | done |
| F-262 | Corpus drawings, text boxes, and watermarks | S73 | L | done |
| F-263 | Layout-backed fields and M23 corpus gate | S73 | L | done |
<!-- AUTOGEN:backlog-M23 END -->

### M24, Modern DOCX authoring completeness

<!-- AUTOGEN:backlog-M24 START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-264 | Complete paragraph property authoring | S74 | L | done |
| F-265 | Complete run property and inline authoring | S74 | L | done |
| F-266 | International and vertical typography | S74 | L | done |
| F-266a | Script identity and font slot resolution | S74 | L | done |
| F-266b | Ruby and emphasis marks | S74 | L | done |
| F-266c | Character grid and vertical text | S74 | L | done |
| F-267 | Complete table style and conditional formatting authoring | S74 | L | done |
| F-268 | Floating and advanced table layout | S74 | L | done |
| F-268a | Advanced table authoring and geometry | S74 | L | done |
| F-268b | Floating table placement and wrap | S74 | M | done |
| F-269 | Complete section page semantics | S74 | L | done |
| F-270 | Complete settings and web settings authoring | S74 | L | done |
| F-271 | Uniform rich header and footer editing | S86 | L | done |
| F-272 | Rich footnote authoring | S86 | L | done |
| F-273 | Rich endnote authoring | S86 | L | done |
| F-274 | Note separators, markers, and restart policy | S89 | L | done |
| F-275 | Cross-story bookmarks, ranges, and annotations | S89 | L | done |
| F-276 | Complete fragment conflict and dependency policy | S89 | L | done |
| F-277 | Glossary and building-block creation | S89 | L | done |
| F-278 | General simple and complex field builder | S90 | L | done |
| F-279 | Pagination field materialization across stories | S90 | L | done |
| F-280 | Captions, sequences, and complete cross-references | S90 | M | done |
| F-281 | Indexes and tables of figures and authorities | S90 | L | done |
| F-282 | Citations and bibliography authoring | S90 | L | done |
| F-283 | Complete numbering-aware navigation fields | S95.2 | L | done |
| F-284 | Stable container-wide template grammar | S95.2 | L | done |
| F-285 | Content control creation and lifecycle | S95.3 | L | done |
| F-286 | Rich, repeating, and typed content controls | S95.3 | L | done |
| F-287 | Custom XML stores and data binding authoring | S95.3 | L | done |
| F-288 | Legacy form field creation | S95.4 | M | done |
| F-289 | Modern Word form authoring | S95.4 | L | done |
| F-290 | Mail-merge package and data-source authoring | S95.4 | M | done |
| F-291 | Tracked insertion and deletion authoring | S99 | L | pending |
| F-292 | Property revisions and move ranges | S99 | L | pending |
| F-293 | Complete comments and modern comment metadata | S99 | L | pending |
| F-294 | Permission ranges and protection integration | S99 | M | pending |
| F-295 | Comparison output as complete revisions | S99 | L | pending |
| F-296 | Collaboration identity and deterministic time policy | S99 | M | pending |
| F-297 | Complete Word drawing anchor and effect authoring | S100 | L | pending |
| F-298 | Shapes, text boxes, groups, and connectors in Word | S100 | L | pending |
| F-299 | AlternateContent, VML, and SVG compatibility authoring | S100 | L | pending |
| F-300 | Charts at arbitrary Word insertion points | S100 | M | pending |
| F-301 | SmartArt and diagram authoring in Word | S100 | L | pending |
| F-302 | Embedded objects, icons, and alternative-format parts | S100 | M | pending |
| F-303 | Drawing and embedded-content layout completion | S100 | L | pending |
| F-304 | Typed package extensibility facade | S101 | L | pending |
| F-305 | Attached templates, web extensions, and task panes | S101 | L | pending |
| F-306 | Executable compatibility attachment and signature rules | S101 | M | pending |
| F-307 | Complete accessibility authoring and audit | S101 | L | pending |
| F-308 | Fully modeled and losslessness diagnostics | S101 | L | pending |
| F-309 | Strict, transitional, and repair-free conformance | S101 | L | pending |
| F-310 | Determinism, resource limits, bindings, and stability gate | S101 | L | pending |
| F-311 | Positioned paragraph frame placement | S101 | M | pending |
| F-312 | Run visual effect render projection | S101 | L | pending |
<!-- AUTOGEN:backlog-M24 END -->

### X, Cross-cutting

Rolling intake PR315 maps to F-X195 for Issues296 and297, also consumed by
Issue313. It adds no F-ID or status change. See its existing approved plan and
HLD14 contract before adopting contributor changes.


<!-- AUTOGEN:backlog-MX START -->
| F-ID | Title | Sprint | Size | Status |
|------|-------|--------|------|--------|
| F-X001 | rdocx-cli tests                             | S36 | M | done |
| F-X002 | README example correctness                  | S36 | S | done |
| F-X003 | Deduplicate the sample generators           | S36 | S | done |
| F-X004 | Fix the shared temp path in the test suite  | S36 | S | done |
| F-X005 | Tag rpptx-v0.1.2                            | S32.2 | S | done |
| F-X006 | Tag the expanded rpptx family               | S37 | S | done |
| F-X007 | Integrate PR 25 and stable crate documentation | S38 | L | done |
| F-X008 | Tag v0.5.0                                  | S38 | S | done |
| F-X009 | README coverage for every workspace crate   | S39 | L | done |
| F-X010 | Tag v0.6.0                                  | S39 | S | done |
| F-X011 | Tag rpptx-v0.2.0                            | S39 | S | done |
| F-X012 | Restore pinned CI toolchains                | S40 | M | done |
| F-X013 | Footnote and endnote placement             | S41 | M | done |
| F-X013a | Footnote line advance                     | S41 | S | done |
| F-X013b | Footnote reservation and splitting        | S41 | L | done |
| F-X013c | Endnotes at the document end              | S41 | M | done |
| F-X014 | Kashida justification values               | S41 | S | done |
| F-X015 | Anchored drawing wrap and alignment model  | S41 | M | done |
| F-X016 | Floating drawing placement and text wrapping | S41 | L | done |
| F-X017 | Notes broken to their own section's width   | S43 | S | done |
| F-X018 | Unknown enumerated values must not fail open | S43 | M | done |
| F-X019 | Paragraph-relative later drawings should wrap | S43 | M | done |
| F-X020 | Refresh the dependency lockfile             | S42 | S | done |
| F-X021 | Hash harness should cover PDF output       | S43 | M | done |
| F-X025 | /verify must run the release regressions   | S43 | S | done |
| F-X024 | Move the theme adapter into rdocx-oxml     | S42 | M | done |
| F-X022 | Tag rpptx-v0.3.0                           | S42 | S | done |
| F-X023 | Tag v0.7.0                                 | S42 | S | done |
| F-X026 | CI must run the release regressions too     | S44 | S | done |
| F-X027 | Wire the golden-PNG gate into something     | S44 | S | done |
| F-X028 | Repair the agent-facing documentation drift | S44 | M | done |
| F-X029 | Path-filtered CI jobs                       | S44 | M | done |
| F-X030 | Decouple the npm package versions           | -   | S | archived |
| F-X031 | Require the CI gate in branch protection    | S58 | S | done |
| F-X032 | Expose complete Word layout results         | S51 | S | done |
| F-X033 | Integrate PR 36 ordered body items          | S51 | S | done |
| F-X034 | Reviewed release notes for every release    | S51 | S | done |
| F-X035 | Tag rpptx-v0.4.0                            | S51 | S | done |
| F-X036 | Tag v0.8.0                                  | S51 | S | done |
| F-X037 | Trace Word glyphs to source paragraphs     | S51 | M | done |
| F-X038 | Cache relayout work across document edits  | S51 | L | done |
| F-X039 | Share layout payloads and transfer reusable engines | S52 | M | done |
| F-X040 | Restart pagination and cache table blocks  | S52 | L | done |
| F-X041 | Remove duplicated glyphs at break opportunities | S52 | M | done |
| F-X042 | Prove headers and footers in PDF output    | S52 | S | done |
| F-X043 | Reuse bundled-fallback caller-font layouts | S52 | M | done |
| F-X044 | Scale paragraph-cache lookup for editors   | S52 | M | done |
| F-X045 | Cache headers and footers transactionally  | S52 | M | done |
| F-X046 | Reuse substituted pages exactly            | S52 | S | done |
| F-X047 | Attribute empty Word paragraphs            | S52 | S | done |
| F-X048 | Dense form table fidelity                  | S53 | L | done |
| F-X049 | Tag rpptx-v0.5.0                           | S53 | S | done |
| F-X050 | Tag v0.9.0                                 | S53 | S | done |
| F-X051 | Honor caller-supplied font family aliases  | S54 | M | done |
| F-X052 | Restore interactive relayout performance   | S55 | L | done |
| F-X053 | Complete layout migration and contribution records | S55 | S | done |
| F-X054 | Integrate PRs 47 through 52                | S56 | L | done |
| F-X055 | Tag v0.10.0                               | S56 | S | archived |
| F-X056 | Tag rpptx-v0.6.0                          | S56 | S | done |
| F-X057 | Tag v0.10.1                               | S56 | S | done |
| F-X058 | Shared multilingual text substrate        | S58 | L | done |
| F-X059 | Tag rpptx-v0.7.0                          | S58 | S | done |
| F-X060 | Tag v0.11.0                               | S58 | S | archived |
| F-X061 | Support staged dependency checkpoints in run-sprint | S58 | S | done |
| F-X062 | Reuse restart pagination with notes and headers | S58 | M | done |
| F-X063 | Avoid duplicate caller-font byte comparisons | S58 | S | done |
| F-X064 | Accept whole-valued decimal table measurements | S58 | S | done |
| F-X065 | Expose tracked table grid changes             | S58 | S | done |
| F-X066 | Classify legacy VML horizontal rules          | S58 | S | done |
| F-X067 | Prime Word fidelity Cargo dependencies        | S58 | S | done |
| F-X068 | Tag rpptx-v0.8.0                          | S58 | S | done |
| F-X069 | Tag v0.11.1                               | S58 | S | done |
| F-X070 | Yank incomplete v0.11.0 packages          | S58 | S | done |
| F-X071 | Integrate PRs 61 through 64                | S62 | L | done |
| F-X072 | Keep paragraph caching across note references | S63 | M | done |
| F-X073 | Restart ordinary-prose pagination within the aggregate cache | S63 | L | done |
| F-X074 | Tag rpptx-v0.9.0                          | S64 | S | done |
| F-X075 | Preserve restart pagination across page-spanning paragraphs | S64 | M | done |
| F-X076 | Tag v0.12.0                               | S64 | S | done |
| F-X077 | Share strict XML lexical validation       | S69 | M | done |
| F-X078 | Tag v0.13.0                               | S69 | S | archived |
| F-X079 | Tag rpptx-v0.10.0                         | S69 | S | done |
| F-X080 | Restore CI release readiness              | S69 | S | done |
| F-X081 | Tag rpptx-v0.11.0                         | S69 | S | done |
| F-X082 | Tag v0.13.1                               | S69 | S | done |
| F-X083 | Close confirmed Issue 67 and intake Issue 69 | S70 | S | done |
| F-X084 | Narrow note-part paragraph cache invalidation | S70 | M | done |
| F-X085 | Memoize restart body identities once per layout | S70 | M | done |
| F-X086 | Provenance-safe restart after body-length changes | S70 | L | done |
| F-X087 | Portable authored Word charts from PR 71 | S71 | L | done |
| F-X088 | Verify and close Issue 69 after S70 fixes | S71 | S | done |
| F-X089 | Capability-led README family | S71 | L | done |
| F-X090 | Accept part-local producer drawing identities | S72 | S | done |
| F-X091 | Serialize unused root default namespaces safely | S72 | M | done |
| F-X092 | Preserve logical reading order in generated PDFs | S72 | L | done |
| F-X093 | Preserve drawings through document comparison staging | S72 | M | done |
| F-X094a | Expose Word collaboration and redline commands in rdocx-cli | S72 | M | done |
| F-X094b | Structured CLI text and layout plus guarded replacement | S72 | L | done |
| F-X094c | Priority rdocx Python collaboration, comparison, layout, and TOC | S72 | L | done |
| F-X094d | rdocx Python sections, styles, rich stories, and hyperlinks | S72 | L | done |
| F-X094e | rpptx Python rendering, comments, and notes | S72 | L | done |
| F-X094f | Prepare the version-aligned Python release paths | S72 | M | done |
| F-X095 | Integrate PRs 77 through 80 and restore deterministic CI | S72 | L | done |
| F-X096 | Align Python distribution versions and release tags | S72 | M | done |
| F-X097 | Preserve namespace-scoped drawings and complex fields in comparison | S73 | M | done |
| F-X098 | Preserve content-control type payloads | S73 | M | done |
| F-X099 | Expose direct body ownership for story items | S73 | M | done |
| F-X100 | Preserve explicit false table toggles | S73 | S | done |
| F-X101 | Honor run-level page breaks during pagination | S73 | M | done |
| F-X102 | Resolve header and footer pictures in their story scope | S73 | M | done |
| F-X103 | Accept standard TOC switches and report rebuild diagnostics | S73 | M | done |
| F-X104 | Render DrawingML picture transparency | S73 | M | done |
| F-X105 | Separate slide-owned placeholders from master header flags | S73 | M | done |
| F-X106a | Expose indexed content mutation and counted replacement in Python | S73 | L | done |
| F-X106b | Expose paragraph and run formatting mutations in Python | S73 | M | done |
| F-X106c | Expose story mutation, hyperlinks, revisions, fields, and XML in Python | S73 | L | done |
| F-X107 | Clone and remove existing table rows | S73 | M | done |
| F-X108 | Replace an existing picture atomically | S73 | M | done |
| F-X109 | Split text runs at Unicode character offsets | S73 | M | done |
| F-X110 | Control field updates on document open | S73 | S | done |
| F-X111 | Attach portable CLI binaries to Rust releases | S73 | L | done |
| F-X112 | Publish the complete S73 package families | S73 | L | done |
| F-X113 | Preserve appended paragraphs in document comparison | S73 | M | done |
| F-X114 | Rebuild TOC entries with document styles and geometry | S73 | M | done |
| F-X115 | Preserve modern comment metadata and identity | S73 | M | done |
| F-X116 | Make Python story reads linear and complete | S73 | L | done |
| F-X117 | Render transparent and large raster pictures safely | S73 | M | done |
| F-X118 | Make notes rendering and replacement safe | S73 | L | done |
| F-X119 | Complete round-three Python authoring and inspection | S73 | L | done |
| F-X120 | Accept fractional DOCX line spacing values | S73 | S | done |
| F-X121 | Adopt PR 123 authored line-chart portability | S73 | S | done |
| F-X122 | Recover the immutable rpptx 0.12.0 release attempt | S73 | M | done |
| F-X123 | Accept producer TOC style variants | S74 | S | done |
| F-X124 | Make content cloning linear and explicit | S74 | M | done |
| F-X125 | Compare table grid changes | S74 | M | done |
| F-X126 | Preserve drawings through comparison acceptance | S74 | M | done |
| F-X127 | Collapse adjacent page break requests | S74 | S | done |
| F-X128 | Preserve Word paragraph and revision identities | S74 | M | done |
| F-X129 | Tolerate unmatched notes placeholders | S74 | S | done |
| F-X130 | Show package depth, footprint, and speed | S74 | L | done |
| F-X131 | Retain only the namespace declarations a root attribute uses | S74 | S | done |
| F-X132 | Match a retained namespace owner by structure, not by identity | S74 | S | done |
| F-X133 | Stop rebinding a canonical prefix on every retained element | S86 | S | done |
| F-X134 | Keep Python story hyperlink snapshots linear | S75 | S | done |
| F-X135 | Integrate PRs 146 through 151 and resolve unassigned reports | S75 | L | done |
| F-X136 | Fix table row breaks and footer-only pages | S75 | L | done |
| F-X137 | Package and CLI safety contribution wave | S76 | L | done |
| F-X138 | Word story and content contribution wave | S76 | L | done |
| F-X139 | Word identity and comparison contribution wave | S76 | L | done |
| F-X140 | Rendering and layout contribution wave | S77 | L | done |
| F-X141 | Word Python contribution wave | S77 | L | done |
| F-X142 | Presentation Python contribution wave | S77 | L | done |
| F-X143 | Revision listing and CLI story contribution wave | S77 | M | done |
| F-X144 | Identity and producer matrices across operations | S78 | L | done |
| F-X145 | Comparison options and redline completion | S78 | L | done |
| F-X146 | Word line height and inline picture spacing | S79 | L | done |
| F-X147 | Complete rdocx Python production checklist | S80 | L | done |
| F-X148 | Complete rpptx Python production checklist | S81 | L | done |
| F-X149 | Word fixture and workflow acceptance gate | S82 | L | done |
| F-X150 | Reconcile issue closure evidence | S82 | M | done |
| F-X151 | Word preservation and comparison PR intake | S78 | L | done |
| F-X152 | Full-story CLI diff and count repair | S79 | M | done |
| F-X153 | Word Python supplemental contribution | S79 | M | done |
| F-X154 | Presentation text and preservation repair | S80 | M | done |
| F-X155 | Presentation drawing API contribution | S80 | L | done |
| F-X156 | Presentation slide and table contribution | S81 | L | done |
| F-X157 | Complete deck-chain authoring checklist | S81 | L | done |
| F-X158 | Presentation fixture and workflow acceptance gate | S82 | L | done |
| F-X159 | Word document validity baseline | S83 | M | done |
| F-X160 | Tolerant style, drawing and measurement reads | S83 | L | done |
| F-X161 | Compact Word XML and namespace preservation | S84 | L | done |
| F-X162 | Per-paragraph section width and pagination | S84 | M | done |
| F-X163 | Plain-line trailing-space fit | S84 | M | done |
| F-X164 | Added shape theme style | S84 | M | done |
| F-X165 | Python and CLI tracked revision view | S84 | M | done |
| F-X166 | Picture and final-block comparison revisions | S84 | L | done |
| F-X167 | Accepted-view exporters and readers | S84 | L | done |
| F-X168 | Current issue and contribution closure evidence | S84 | M | done |
| F-X169 | Reconcile live contributions and open issue contracts | S84 | L | done |
| F-X170 | High-level Word style formatting API | S84 | M | done |
| F-X171 | Pin LibreOffice for macOS Python acceptance | S85 | S | done |
| F-X172 | Unified release artifacts and provenance | S86 | L | done |
| F-X173 | Prepare unified rpptx 0.13.0 family | S86 | M | done |
| F-X174 | Prepare unified rdocx 0.15.0 family | S86 | M | done |
| F-X175 | Refresh CLI archive evidence after release hardening | S87 | S | done |
| F-X176 | Repair unified release inventory and respin PowerPoint | S88 | M | done |
| F-X177 | Accept unified fontdb source features | S89 | S | done |
| F-X178 | Clearable direct run formatting setters | S92 | S | done |
| F-X179 | Correct multi-paragraph comment threads from PR 271 | S90 | S | done |
| F-X180 | Correct cell nil and none border precedence | S90 | S | done |
| F-X181 | Ignore page and column breaks inside table cells | S90 | S | done |
| F-X182 | Honor direct table alignment | S90 | M | done |
| F-X183 | Correct table margins and legacy positioning | S90 | M | done |
| F-X184 | Safe comment ownership during content removal | S90 | L | done |
| F-X185 | Expose comment anchor text and story location | S90 | M | done |
| F-X186 | Move comment anchors without losing threads | S90 | M | done |
| F-X187 | Scoped paragraph and cell text replacement | S90 | M | done |
| F-X188 | Preserve comment ownership when replacing or removing whole stories | S90 | L | done |
| F-X190 | Preserve cached text in multi-run complex field story snapshots | S90 | M | done |
| F-X192 | Complete the remaining Word bibliography catalogue | S98 | L | pending |
| F-X191 | Ignore namespace declarations in numbering reader completeness | S90 | S | done |
| F-X189 | Prepare Word 0.16.0 and PowerPoint 0.14.0 families | S90 | L | done |
| F-X193 | Preserve semantic mark highlights through nested HTML runs | S91 | S | done |
| F-X194 | Complete Python table text and indentation APIs | S91 | M | done |
| F-X195 | Honor caller fonts and variable styles across render paths | S91 | L | done |
| F-X196 | Validate visible paragraph content without false empty warnings | S91 | S | done |
| F-X197 | Unify Python colour inputs and font colour formats | S91 | L | done |
| F-X198 | Preserve alternate text-box copies during scoped replacement | S91 | M | done |
| F-X199 | Model namespace-qualified empty table cell margins | S91 | S | done |
| F-X200 | Complete Python Word formatting and list parity | S91 | L | done |
| F-X201 | Complete Python section stories and page authoring | S91 | L | done |
| F-X202 | Complete Word tables pictures and internal links | S91 | L | done |
| F-X203 | Complete Python Word document operations and validation | S91 | L | done |
| F-X204 | Complete shared CLI one-shot editing commands | S91 | L | done |
| F-X205 | Complete Python PowerPoint text fill and export parity | S91 | L | done |
| F-X206 | Complete PowerPoint shape authoring and live handles | S91 | L | done |
| F-X207 | Persist PowerPoint autofit and implement fit_text | S91 | L | done |
| F-X208 | Author PowerPoint footer fields themes and transitions | S91 | L | done |
| F-X209 | Edit PowerPoint masters layouts and themes | S91 | L | done |
| F-X210 | Extend metric-compatible fonts and bullet fallbacks | S91 | L | done |
| F-X211 | Complete Python script compatibility and safe XML access | S91 | L | done |
| F-X211a | Word checked XML owners and resource admission | S91 | L | done |
| F-X211b | PowerPoint checked XML owners | S91 | L | done |
| F-X211c | Integrated Python compatibility and causal errors | S91 | L | done |
| F-X211d | Repair Word compatibility owners and aliases | S91 | L | done |
| F-X212 | Align native accessibility with visible paragraph content | S91 | M | done |
| F-X213 | Preserve TOC entry boundary paragraphs during rebuild | S91 | M | done |
| F-X214 | Bound recursive PowerPoint parsing and traversal | S91 | L | done |
| F-X215 | Create charts in Python and replace existing chart data | S91 | L | done |
| F-X216 | Import complete slides and merge decks with source formatting | S91 | L | done |
| F-X217 | Import HTML and Markdown through public Word surfaces | S91 | L | done |
| F-X218 | Export presentations as semantic HTML and Markdown | S91 | L | done |
| F-X219 | Qualify full-range text watermark interoperability | S98 | M | pending |
| F-X220 | Embed fonts through both native and public package families | S91 | L | done |
| F-X221 | Prepare Word 0.16.1 and PowerPoint 0.14.1 patch releases | S91 | L | done |
| F-X222 | Restore linear Word story range inventory and empty owners | S91 | M | done |
| F-X223 | Qualify native Word embedded multi-face interoperability | S95.11 | M | done |
| F-X224 | Repair hosted release tool and stack routing | S91.1 | M | done |
| F-X225 | Keep DrawingML text-style parsing within the default WASM stack | S91.1 | M | done |
| F-X226 | Release superseded relationships after checked PowerPoint XML edits | S91.1 | M | done |
| F-X227 | Execute the unchanged first-draft compatibility corpus in owner CI | S91.1 | L | done |
| F-X228 | Qualify faster CI without weakening gates | S92 | M | done |
| F-X229 | Repair comparison reconstruction correctness | S92 | L | done |
| F-X230 | Group comparison changes for readable revisions | S92 | M | done |
| F-X231 | Preserve PowerPoint HTML import whitespace | S92 | M | done |
| F-X232 | Render legal revisions and qualify checked XML repros | S93 | L | done |
| F-X233 | Repair paragraph border geometry | S93 | M | done |
| F-X234 | Preserve supported LaTeX conversion structure | S93 | M | done |
| F-X235 | Qualify equation layout against native Word | S93 | L | done |
| F-X236 | Measure public setter inlining before changing policy | S93 | S | done |
| F-X237 | Restore linear Python table owner inventory | S92 | L | done |
| F-X238 | Restore python-docx Word names from the first-draft corpus | S94 | L | done |
| F-X239 | python-pptx notes names and refusal of silent zero values | S94 | M | done |
| F-X240 | Python and CLI signing and signature verification | S94 | M | done |
| F-X241 | Python and CLI form reading and filling | S94 | M | done |
| F-X242 | Form control geometry and AcroForm field model | S97 | L | pending |
| F-X243 | Field appearance streams, full-font resources and conformance | S97 | L | pending |
| F-X244 | Signature field, bindings and CLI option | S97 | M | pending |
| F-X245 | Preserve chart data changes in Word comparison | S93 | L | done |
| F-X246 | Honor chart legend position and overlay during rendering | S93 | L | done |
| F-X247 | Preserve the common LaTeX inputs reported in Issue365 | S94 | L | done |
| F-X248 | Validate identified paragraphs inside block content controls | S95 | M | done |
| F-X249 | Set typed content control values as Word does | S95 | M | done |
| F-X250 | Complete everyday Word chart equation list and note APIs | S95.11 | L | done |
| F-X251 | Refuse invalid Word values before publication | S95 | M | done |
| F-X252 | Refuse newly invalid Word raw XML atomically | S95 | M | done |
| F-X253 | Honor imported chart types and hidden master shapes | S95 | M | done |
| F-X254 | Refuse invalid PowerPoint values XML and empty edits | S95.11 | L | done |
| F-X255 | Prepare Word 0.16.2 and PowerPoint 0.14.2 patch releases | S95 | L | done |
| F-X256 | Refuse ambiguous Word numeric units and preserve line spacing | S95 | M | done |
| F-X257 | Complete remaining Word names and legacy dropdown diagnostics | S95 | L | done |
| F-X258 | Complete remaining PowerPoint names color and language contracts | S95 | M | done |
| F-X259 | Repair reviewed consistency defects and strengthen acceptance gates | S95.3 | M | done |
| F-X260 | Restore live handles and bound structural edit cost | S95.3 | L | done |
| F-X261 | Resolve Word package preservation and inspection contributions | S95.3 | L | done |
| F-X262 | Resolve PowerPoint authoring and table-render contributions | S95.3 | L | done |
| F-X263 | Prepare Word 0.16.3 and PowerPoint 0.14.3 patch releases | S95.3 | L | done |
| F-X264 | Repair Word defaults package inspection and comment projection | S95.4 | L | done |
| F-X265 | Preserve fragment relationship targets and duplicate styles | S95.4 | M | done |
| F-X266 | Bound Word body reads and structural edit cost | S95.4 | L | done |
| F-X267 | Bound PowerPoint mutation cost across public publishers | S95.4 | L | done |
| F-X268 | Bound Word owner inventory and unchanged package staging | S95.4 | L | done |
| F-X269 | Qualify PowerPoint shadow falloff and wipe paint domains | S98 | M | pending |
| F-X270 | Prepare Word 0.16.4 and PowerPoint 0.14.4 patch releases | S95.4 | L | done |
| F-X271 | Restore pinned viewer downloads and planning policy | S96 | M | done |
| F-X272 | Preserve existing revisions during document comparison | S96 | L | done |
| F-X272a | Compare and resolve footnote ownership and lifecycle | S96 | L | done |
| F-X273 | Repair header body clearance and complete TOC navigation | S96 | L | done |
| F-X274 | Honor section and field page-number formats | S96 | M | done |
| F-X275 | Prepare Word 0.17.0 and shared/PowerPoint 0.15.0 with strict SemVer gates | S96 | L | done |
| F-X276 | Complete rpptx fit, table rows, fit text, Markdown and slide indexing | S96 | M | done |
| F-X277 | Complete Issue432 through child stories, completion umbrella | S96 | L | done |
| F-X277a | Emit authored radical degrees and preserve imported absence | S96 | S | done |
| F-X277b | Complete Word-like notes, links and numbering | S96 | L | done |
| F-X277c | Complete cells, authored TOC and chart-excluding replacement agreement | S96 | M | done |
| F-X278 | Complete Word rendering fidelity and font policy | S96 | L | done |
| F-X279 | Complete Issue434 through children, completion umbrella | S96 | L | done |
| F-X279a | Expose owned revision text and one kind vocabulary | S96 | M | done |
| F-X279b | Complete comments, comparison and insert_document | S96 | L | done |
| F-X279c | Author comment markup and styles without changing reply ranges | S96 | M | done |
| F-X279d | Author crossing comment replies with initials | S96 | M | done |
| F-X280 | Complete Issue435 through child stories, completion umbrella | S96 | L | done |
| F-X280a | Refuse negative authored shape sizes before publication | S96 | S | done |
| F-X280b | Complete validation and damaged-input refusal | S96 | L | done |
| F-X280c | Validate stored PresentationML packages through the public file route | S96 | M | done |
| F-X281 | Complete picture, chart, export and layout fidelity | S96 | XL | done |
| F-X282 | Bound edit cost across styles, body and cells | S96 | M | done |
| F-X283 | Bound whole-cell setters and Python open-replace-save cost | S96 | L | done |
| F-X284 | Review performance and memory and rank optimization work | S96.1 | M | done |
| F-X285 | Complete carried numerical performance targets | S96.1 | L | in-progress |
| F-X286 | Qualify and reduce memory footprint and retained history | S96.1 | L | in-progress |
| F-X287 | Repair note comparison after Word-save normalization | S96.1 | L | in-progress |
| F-X288 | Repair seven native ordinary furniture-frame differences | S96.1 | L | in-progress |
| F-X289 | Requalify historical native kerning and right-edge coverage | S96.1 | L | in-progress |
| F-X290 | Repair measured legacy Word kerning and line-number edge differences | S96.1 | L | in-progress |
| F-X291 | Preserve whole-word runs in word-granularity comparison | S96.1 | M | done |
| F-X292 | Move complete comment-thread anchors with their root | S96.1 | L | in-progress |
| F-X293 | Align grid-span and cell-merge empty-cell handling | S96.1 | M | in-progress |
| F-X294 | Repair default and sparse comparison throughput regression | S96.1 | L | in-progress |
| F-X295 | Gate per-call work budgets and scaling ratios in tracked tests | S96.1 | M | done |
| F-X296 | Linearize cell paragraph location and keyed package lookups | S96.1 | M | in-progress |
| F-X297 | Publish Word edits without save-twice proofs or re-parse change detection | S96.1 | L | done |
| F-X298 | Share Word models copy-on-write and splice the owner inventory | S96.1 | XL | in-progress |
| F-X299 | Share PowerPoint package metadata copy-on-write and bound structural commits | S96.1 | L | in-progress |
| F-X300 | Reuse bundled fonts and index shaping and layout caches | S96.1 | M | done |
| F-X301 | Share media and caller-font bytes through layout, export and output | S96.1 | L | done |
| F-X302 | Prefilter and single-pass text replacement | S96.1 | M | in-progress |
| F-X303 | Reduce package open copies and XML capture allocations | S96.1 | M | in-progress |
| F-X304 | Release the GIL for open, save and structural edits | S96.1 | S | in-progress |
| F-X305 | Render and export pages in parallel behind a feature | S96.1 | M | in-progress |
| F-X306 | Dedup PDF images and renumber fonts for a reusable deterministic engine | S96.1 | L | done |
| F-X307 | Store compressed media and raw-copy unchanged ZIP entries | S96.1 | M | in-progress |
| F-X308 | Reduce binary size and tune build profiles | S96.1 | L | done |
| F-X309 | Preserve UTF-8 BOM story-part parsing and physical offsets | S96.1 | M | in-progress |
| F-X310 | Refuse unsavable characters in body paragraph text and run appends before publication | S96.1 | S | in-progress |
| F-X311 | Refuse unsavable characters in hyperlink relationship targets | S96.1 | M | done |
| F-X312 | Preserve tab, line feed and carriage return in hyperlink relationship targets | S96.1 | S | done |
| F-X313 | Return an error instead of panicking when Python hyperlink appends exhaust relationship ids | S96.1 | M | done |
| F-X314 | Preserve tab, line feed and carriage return in Word part attribute values | S96.1 | L | done |
| F-X315 | Return an error instead of panicking when rich mail merge exhausts template relationship ids | S96.1 | S | done |
| F-X316 | Keep each record's images and fragment parts in rich section mail merge | S96.1 | M | done |
| F-X317 | Preserve tab, line feed and carriage return in PowerPoint theme names | S96.1 | S | in-progress |
| F-X318 | Give rich mail merge header and footer copies fresh identities and keep imported bookmark ids distinct | S96.1 | L | done |
| F-X319 | Keep region row fragment note and comment references in rich mail merge | S96.1 | S | done |
| F-X320 | Write story editor items without redundant namespace declarations | S96.1 | M | done |
| F-X321 | Move the stable family to 0.18.0 and the incubating family to 0.16.0 | S96.1 | S | pending |
| F-X322 | Close the Word body baseline residuals at 11 and 24 pt | S96.1 | M | pending |
| F-X323 | Return the current layout after an owned text replacement | S96.1 | S | done |
| F-X324 | Escape story text and part names in CLI Markdown conversion | S96.1 | S | done |
| F-X325 | Keep rpptx-cli lint-clean without the default template feature | S96.1 | S | done |
| F-X326 | Remove the temporary directories the issue435 tests create | S96.1 | S | done |
| F-X327 | Evaluate fields in even headers and footers while even and odd headers are off | S96.1 | S | done |
| F-X328 | Compile the rpptx integration tests with only the default template feature | S96.1 | S | done |
| F-X329 | Give template range copies their own header pictures and references | S96.1 | M | done |
| F-X330 | Keep document text literal in Markdown conversion | S96.1 | S | done |
| F-X331 | Keep references from outside a template range resolving to its repeated bookmarks | S96.1 | S | done |
| F-X332 | Make the CI gate fail when any required CI job fails | S96.1 | S | done |
| F-X333 | Credit template range header copies in the scoped Field work ledger | S96.1 | S | pending |
| F-X334 | Write field results without a redundant run-level w namespace | S96.1 | M | done |
| F-X335 | Keep bold and italic markers next to punctuation working in Markdown conversion | S96.1 | S | done |
| F-X336 | Render a scalar beside a field in a header or footer template range | S96.1 | S | pending |
| F-X337 | Keep adjacent code runs as separate code spans in Markdown conversion | S96.1 | S | done |
| F-X338 | Expand template ranges owned by a text box | S96.1 | S | in-progress |
| F-X339 | Evaluate loop variables inside notes and comments of a template range | S96.1 | S | pending |
| F-X340 | Write mail merge and bibliography source parts without redundant namespace declarations | S96.1 | S | done |
| F-X341 | Render templates whose range or condition drops the only section naming a header | S96.1 | S | pending |
| F-X342 | Write retained run content without redundant namespace declarations | S96.1 | S | done |
| F-X343 | Rebuild tables of contents, generated tables and the bibliography style in parts that start with a byte order mark | S96.1 | S | done |
| F-X344 | Import the inline HTML emphasis that Markdown conversion writes | S96.1 | S | done |
| F-X345 | Write ruby text in Markdown conversion | S96.1 | S | pending |
| F-X346 | Expand template ranges that hold legacy form fields | S96.1 | S | pending |
| F-X347 | Keep settings children in the Word namespace under a group that rebinds w | S96.1 | S | in-progress |
| F-X348 | Leave external hyperlink anchors unrenamed in template ranges and rich merge | S96.1 | S | in-progress |
| F-X349 | Keep no-break and soft hyphens in field result text | S96.1 | M | pending |
| F-X350 | Render templates that hold argument-free complex and simple fields | S96.1 | S | pending |
| F-X351 | Import the line breaks Markdown conversion writes in headings and table cells | S96.1 | S | in-progress |
| F-X352 | Render nested template ranges whose inner array is empty | S96.1 | S | pending |
| F-X353 | Align template copy field credits with XML spans and quoted switches | S96.1 | M | pending |
| F-X354 | Write generated note items with only destination-missing namespace bindings | S96.1 | S | pending |
| F-X355 | Give retained-content publication the final modeled-owner namespace scope | S96.1 | M | pending |
| F-X356 | Make closed-stdout CLI checks wait for a pipe with no reader | S96.1 | S | in-progress |
| F-X357 | Write full styles parts without redundant generated namespace declarations | S96.1 | M | pending |
| F-X358 | Place ruby under its actual run owner and retain its imported base text | S96.1 | L | pending |
| F-X359 | Reuse exact surviving heading-fragment bookmarks on repeated TOC rebuild | S96.1 | M | pending |
| F-X360 | Preserve unquoted UNC hyperlink locations during copied-reference remapping | S96.1 | S | done |
| F-X361 | Reuse template Source buffers for byte-identical edit plans | S96.1 | S | in-progress |
| F-X362 | Borrow qualified template inventory Source ranges without duplicate materialization | S96.1 | M | pending |
| F-X363 | Use physical template table-child offsets in BOM parts | S96.1 | S | done |
| F-X364 | Use physical modeled namespace-owner spans in BOM parts | S96.1 | S | done |

| F-X365 | Return original qualified paragraph locations from template formatting | S96.1 | M | done |

| F-X366 | Bound staged output preparation through nested revisions | S96.1 | M | done |

| F-X367 | Bound shared-owner reuse checks | S96.1 | M | done |

| F-X368 | Close Markdown import error priority contract | S96.1 | S | in-progress |

| F-X369 | Close scoped Markdown break failure-priority contract | S96.1 | S | in-progress |

| F-X370 | Keep plain whitespace outside Markdown emphasis spans | S96.1 | S | in-progress |

| F-X371 | Preserve bookmark registry membership during TOC ID permutations | S96.1 | S | done |

| F-X372 | Align template callback aggregate expectations with original owners | S96.1 | S | done |

| F-X373 | Persist compatibility child leases before observation and qualify graceful cleanup | S96.1 | S | in-progress |

| F-X374 | Preserve companion ownership in Native document insertion | S96.1 | L | pending |

| F-X375 | Preserve row boundary XML through span and omission edits | S96.1 | M | in-progress |

| F-X376 | Keep semantic paragraph properties when merging table cells | S96.1 | M | done |

| F-X377 | Qualify read-only process snapshots without setuid ownership assumptions | S96.1 | S | pending |

| F-X378 | Remap note and comment references in copied fragment stories | S96.1 | M | pending |

| F-X379 | Preserve inherited numbering when consuming grid-edit cells | S96.1 | M | in-progress |

| F-X380 | Keep selected fragment story styles and numbering owned | S96.1 | M | pending |

| F-X381 | Preserve selected modern comment metadata during fragment import | S96.1 | M | pending |

| F-X382 | Preserve namespace context through copied comment serialization | S96.1 | M | in-progress |
| F-X383 | Compare changed text leaves containing XML character references | S96.1 | M | in-progress |
| F-X384 | Preserve equivalent split text within controls fields and text boxes | S96.1 | L | pending |
| F-X385 | Preserve source correlation for drawing runs at complex field boundaries | S96.1 | M | pending |
| F-X386 | Keep generated empty run properties from creating false resolved revisions | S96.1 | M | in-progress |
| F-X387 | Track supported run formatting changes within protected owners | S96.1 | L | pending |
| F-X388 | Compare paragraph count and alignment changes inside table cells | S96.1 | M | pending |
| F-X389 | Preserve final paragraph terminators through hyperlink boundary comparison | S96.1 | M | pending |
| F-X390 | Carry supported bookmarked heading boundaries during comparison | S96.1 | M | pending |
| F-X391 | Resolve ordinary tracked note owner removal with actual custody proof | S96.1 | L | pending |
| F-X392 | Make moved footnote reference comparisons safe under exact native identity | S96.1 | L | pending |
| F-X393 | Borrow replay Source bytes without duplicate retained buffers | S96.1 | M | in-progress |
| F-X394 | Bound saved-body edit work across qualified unchanged blocks | S96.1 | XL | pending |
| F-X395 | Preserve hyperlinks in imported simple field results | S96.1 | M | pending |

<!-- AUTOGEN:backlog-MX END -->

F-X318 and F-X319 register two pre-existing rich mail merge defects found during the F-X316 microscope on 2026-11-13: header and footer copies of a merged fragment keep bookmark references the importer never renames, and the region row path renames fragment bookmarks twice. The user chose under Q-S961-INT-32 to fix both in S96.1. F-X320 registers the story editor's redundant namespace declarations, the retained F-X286 P1 302-byte difference, for S97. All three are pending, undesigned and unclaimed.

F-X316 and F-X317 register two defects reproduced on 2026-11-12 (evidence in ~/rdocx-temp-custody-20261112/s961-candidate-bugs-1). Native `mail_merge_sections_rich` keeps only the first record's package, so images and fragment parts of later records point at record 1's media or at a missing relationship (Q-S961-INT-21). `Presentation::set_theme_name` writes tab, line feed and carriage return literally, so they read back as a space (Q-S961-INT-26). The user directed the INT to handle both, and each gets its own story following the earlier routing. Both are pending, undesigned and unclaimed.

F-X314 and F-X315 register two defects found by the F-X312 and F-X313 design inventories on 2026-11-12. Word part attribute values such as `w:tooltip` are written with a literal tab, line feed or carriage return that reads back as a space (Q-S961-INT-15). Native `mail_merge_rich` and `mail_merge_sections_rich` return Result but can panic through `embed_image` on a template whose relationship ids are exhausted (Q-S961-INT-19). The user routed each to a new S96.1 story. Both are pending, undesigned and unclaimed. F-X313 grows to M under Q-S961-INT-16, covering the Markdown and HTML importer panics. Registration is not a reproduction, source fix or completion.

F-X313 registers a defect found by the F-X311 design on 2026-11-12. Python body and cell `Paragraph.add_hyperlink` raise PanicException on an opened package whose main relationships already hold `rId4294967295`, while `Document.add_hyperlink_to_story` raises RdocxError. The user routed it to a new S96.1 story under Q-S961-INT-12. It is pending, undesigned and unclaimed. Registration is not a reproduction, source fix or completion.

F-X312 registers a defect found by the F-X311 design inventory on 2026-11-12. A hyperlink URL holding a tab, line feed or carriage return, which XML 1.0 can carry, is not preserved. A body paragraph reads it back as a space and a story route fails with "authored hyperlink relationship was lost". The user routed it to a new S96.1 story under Q-S961-INT-11. It is pending, undesigned and unclaimed. Registration is not a reproduction, source fix or completion.

F-X311 registers a defect found by the F-X310 route inventory on 2026-11-12. An external hyperlink URL holding a character XML 1.0 cannot carry is accepted and the later save fails in the relationships part. The user routed it to a new S96.1 story under Q-S961-INT-08. It is pending, undesigned and unclaimed. Registration is not a reproduction, source fix or completion.

F-X310 registers a defect found during the F-X286 investigation on 2026-11-12. Body Paragraph.text accepts a character XML 1.0 cannot carry, advances the revision and only the later save fails. The user routed it to a new S96.1 story under Q-S961-INT-06. It is pending, undesigned and unclaimed. Registration is not a reproduction, source fix or completion.

F-X309 owns Issue447 UTF-8 BOM story-part failure. Its approved, reviewed implementation is integrated locally at8ff003d8f68203f7272dd8ecdaa60ea50679c801 with actual scoped Native, installed Python and CLI evidence. It remains in-progress under codex with final composition, schema, package, binding, WASM, hash and sprint gates pending. Original numerical/memory/native obligations and the14static-review dispositions remain unchanged. No Done or issue closure follows from this checkpoint.

F-X295 through F-X308 register the 2026-11-09 static performance review at the user's request. At registration they were pending, unclaimed and undesigned. All14 designs are now approved, and the live rows record current delivery status. Each retains its F-X284 dependency. The user retained all26 stories in S96.1, superseding recommended scheduling deferrals. They change no F-X285, F-X286, F-X291 or F-X294 obligation and create no timing, memory or completion credit. Story definitions are in `docs/hld/14-development-backlog.md`, S96.1 static performance review registration.

F-X295 is done only at its approved genuine LOCAL provider implementation checkpoint, integrated at `fb62fc2fbef085958196976a4f07c579eea81fda`. Its31 selected runtime cases, seven policies, scoped type/lint and independent source review apply. Collection500+2 and source8 custody retain their separate scopes. The plan stays approved with complete catalogue functionality, all original numerical, memory, Native and risk riders pending. AS_BUILT and SPRINT_TRACKER wait for final acceptance. Its integrated source is an ancestor of the canonical Base used to claim its consumers. No final delivery or issue closure follows.

Issue430 remains part of the existing F-X272 completion contract. Its complete
footnote topology, ignored-story consistency, lifecycle and paragraph alignment
work is delegated to F-X272a under the approved reviewed contract. Parent C1 and
the child use distinct worktrees and require serial semantic reconciliation.
No parent provider or final acceptance follows from this delivery split.

Q-A430-28 has an explicit user-approved one-release exception. Only the native
positive for two physical footnote references sharing one normal definition is
unobserved under user-approved acceptance exception, never passed. The
[approved decision and V3/V4/V5 evidence](/private/tmp/rdocx-cross-review/Q-A430-28-native-evidence-decision.json)
are reconciled in the existing F272 plan. A430-6/7 and Q-A430-22 physical
inventory/cleanup/custody/atomicity, library lifecycle and reopen, applicable
bindings/CLI, SDK including expected-invalid controls and native actual
comparison-output checks on Word-admitted inputs remain mandatory.
Stable follow-up R-A430-28: re-evaluate this unproved native same-owner positive
on a later Word release and retain the prior negative evidence. This is not a
permanent waiver or a new F-ID. No feature status/count, provider readiness,
Issue430implementation authority or publication approval changes.

The new S96 intake adds F-X276 through F-X282, pending and unclaimed, mapping
Issues 431 to 437 and PRs 438, 441, 440, 444, 439, 442 and 443 respectively.
Issue434 is one story F-X279 with an F-X272 provider dependency, not a second
F-X272 scope. Issue430 remains under F-X272 and Issue429 remains under F-X275.
Issues 264, 281 and 377 stay open, and Issue381 stays with S97. Provider edges
are F-X277 to F-X272, F-X279 to F-X272, and F-X280 to F-X277 and F-X272. Other
new stories have no invented product edge. Q-S96-07 is answered: bundled default, explicit system-fallback opt-in, and caller fonts highest. The choice blocker is removed. A278-7 remains unmet. The later Issue445 intake adds F-X283, pending and unclaimed, mapping Issue445 and PR443 at head `7b3dcd0e4a3f89c4ecc7b88718c68a9a58159ad8`. It is a genuinely additional story, not an F282 repair reset, and keeps the existing 44 A-ID rows and F282's original three A-IDs and exhausted design peers. F-X283 has no provider edge. Shared facade, binding and HLD files make it a resource serial after F-X282. The earlier 12-story 43-to-63 and combined 57-to-83 figures remain historical, and F-X283 effort is unestimated pending design.


F-X277 is split without reducing Issue432 scope. F-X277a independently owns A277-1 and has no provider edge. F-X277b owns A277-2 through A277-8 and retains F-X272. The parent closes only after both children and its F-X272 edge satisfy actual gates. F-X280 retains its F-X277 and F-X272 dependencies. These child rows are delivery decomposition of existing scope, not two new issue contracts or extra aggregate effort. Original design peers remain exhausted. No status or provider completion follows from registration.

F-X272a is done only as the approved genuine LOCAL provider implementation
checkpoint at integrated1c69b7e0. Its approved plan retains all final acceptance
riders and Q28 UNPROVED. F-X277b owns exactly A277-2/3/6 and uses that completed
child dependency for separate-worktree implementation. This operative rule
supersedes the older broad B range and its implementation-wide F-X272 edge.
F-X277 still closes only after F-X272 and all three children qualify. F-X279b
and both completion umbrellas retain their full parent barriers. F-X277b is
done only at its approved genuine LOCAL checkpoint after integration07f79679
and clean Root implementation final2. Its plan and final riders stay pending.
F-X280b consumes the actual completed F-X272a plus F-X277b child chain, with
both integrations ancestors of its clean Base and all final C1/open/OPC
composition retained. No delivery ledger or final native/schema/full result
follows from either prefix status.


F-X279c is a prepared draft split of complete A279-2/C2. Root adoption and
approval are pending. It consumes existing integrated comment/style APIs with
minimal lower comments serializer/admission hunks. It does not consume C1,
comparison or insert_document providers. F279b's actual F272 barrier and all
remaining outcomes stay. The umbrella additionally waits for C on adoption.
Original exhausted design peers and implementation cap remain unchanged.

Root adopts the exact F-X279c split and approves its design after the independent
Codex final review. C owns complete original A279-2/C2. All older draft or
proposed C ownership text above is historical. B keeps A1/3/5/6, P1/P2 and its
actual F272 barrier. The umbrella requires F272 plus A/B/C. The exact permitted
lower comments writer/admission hunks reconcile with frozen C1 parser/scope
hunks. The reviewed product Base987027d4 enters no product change here. Normal
clean claim is next. All review caps and final/native gates remain unchanged.


F-X279d is a draft complete A279-1 authoring/initials split, pending independent
Root adoption/approval. Existing baseline authoring helpers, not unfinished C1
or C2 services, are the proposed dependency boundary. Preserve C2 neighbor code.
B retains P1/P2/C6 composition and actual F272 implementation readiness. Parent
requires D only after adoption, alongside F272/A/B/C and all final/native riders.
No claim, approval, provider completion or review-cap reset is recorded here.

F-X279d is integrated as reviewed at f89a8c9f after clean independent pass2,
Root final review and source reconciliation. Delivery stays in-progress pending
fresh Word and final union acceptance. B retains comparison composition and F272.


## S96 release carry to S96.1, Q-S96-16

User-approved on2026-11-08. S96 releases reviewed implemented behavior with explicit known limitations. F-X284starts the successor with an authenticated performance/memory review. F-X285owns numerical F-X268flat/linear/407and F-X282A282-1toA282-3andF-X283A283-1toA283-4qualification that remains unmet or unperformed, preserving each original criterion rather than inventing replacements. Non-numerical correctness and structural/ownership obligations remain S96gates. F-X286owns unfinished F-X268A7/Q18/Q22memory/RSS/equivalence/calibration/history qualification and review-ranked memory improvements. No failed/pending check becomes passed. Historical F-X268stays done, successor stories stay pending, and no current completion count is changed by this planning entry. Issues437/445remain open while their carried criteria are unmet. S97and later sprint numbering are preserved.

## Approved Word-save limitation carry to S96.1

The user approved releasing with both observed Word-save limitations and a fix story in S96.1. Pending F-X287 owns repair and native qualification of note-plus-body-text saves and mixed-author note histories. Issue430 remains open. This carry does not turn a failed or unperformed native check into a pass, reset F-X272/F-X272a provider status or peer caps, or waive any other native, schema, binding, CLI, Source/resource, package or release gate. Q-A430-28 remains a separate exact unproved exception.

The note-plus-body-text middle save opens, lists revisions and no-op serializes with member bytes preserved, but Accept All, Reject All and unrelated body comparison refuse with `body custody pair is inside a revision`. The mixed pending and A-already-accepted saves refuse B rejection with `cannot remove the final paragraph mark`. Each failed action is atomic relative to its immediate pre-action state. Earlier successful actions remain committed. In the fully pending mixed input, resolving A first can return successfully and retire all custody markers while B revisions remain pending. That successful marker loss does not satisfy the open-lifetime preservation requirement. The B-already-accepted intermediate has the separately recorded successful A destinations, which do not qualify the other mixed inputs.

F-X287 requires the normal design, claim, implementation, review and qualification lifecycle. No design plan is created by this registration, and no status, delivery count or historical provider completion is reset. The original45A/14G matrices remain its affected repair obligations, not completed or removed rows. The actual RC3 evidence remains at `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh/native-middle-rc3-runtime-probe-1/RESULT.json` and `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh/native-mixed-rc3-runtime-probe-1/CORRECTED_RESULT.json`. Their original failures, `RESULT.json`, transport receipts, intermediate packages and `FAILED_ACTION_ATOMICITY.json` remain preserved. The mixed graph correction changes only the definition inventory reader, not product outcomes or bytes.

## Approved seven-case ordinary-frame release carry

F-X288 owns only the user-approved seven-case ordinary header/footer frame carry: six0.551202pt edge errors against the unchanged0.5pt criterion and the explicit-text footer off-page frame/144pt following-flow difference. Preserve failed observations, nominal source fonts and authored offsets. Issue424 stays open. F-X288 is pending design, unclaimed and not completed. General body frames, drop caps and the separate row-split disposition are outside its scope. All other native, runtime, safety and release gates remain required.

The exact seven F273 A3 cases and immutable evidence paths are retained in the operative F-X273/F-X275 plan sections. This explicit release exception does not relabel failed0.5pt comparisons as passes or infer a matching source-supported oracle disposition. No new plan, claim, provider-status change, completion count or peer-cap reset follows from this registration.

## Approved historical native right-edge qualification carry

F-X289 is pending design and unclaimed in S96.1. It owns only the user-approved historical native kerning/right-edge qualification limit: fresh checks do not prove equivalence to all50older measurement instances. These are not50named files. Original tests, failed/absent measurements, the0.5pt metric and fresh reported-case checks remain intact. Recover/authenticate the original logical instance map or explicitly review a replacement finite qualification contract before closing that debt. No other current failure, source policy, public reproduction, A8 operation union or native/runtime/release gate is waived. Other approved carries and all existing statuses/caps remain separate.

The operative F273/F275 sections retain the exact approval and original obligation. F-X289 registration creates no plan file, claim, implementation, qualification pass or delivery credit.

## Approved four-case current Word rendering carry

F-X290 is pending design and unclaimed in S96.1. It owns only the user-approved three measured legacy Word compatibility kerning/superscript cases and one measured line-number edge. The legacy cases are k1-threshold-1, k1-threshold-3 and k1-threshold-4 under the original mode12/default-compatibility profile, with maxima3.715936pt,3.715936pt and4.946208pt. The fourth case is label3bottom in native-line-style-enabled-explicit-defaults at0.511225pt against0.5pt. Preserve every failed outcome and the unchanged0.5pt metric. The single mode15direct-enabled control passes, but does not qualify all threshold/superscript variants. Historical50instance recovery remains separately owned by F-X289. No other current failure, source policy, native/runtime/release gate, provider status, completion count or review cap changes.

Exact case/evidence boundaries are retained in the existing F273/F275 plans. This registration creates no new plan file, claim, completed status or delivery credit.

## S96.1 all-open-record scope

The user explicitly included every open GitHub issue and PR in S96.1 on2026-11-09 except Issues264,281and377. Issue381 remains parked in S97 with F-X242/F-X243/F-X244. The authenticated intake currently selects Issues424,430,437,445and446 and finds no open PR. Existing owners remain F-X288,F-X287andF-X285/F-X286. Issue446 cases1,2and3 map separately to pending F-X291,F-X292andF-X293. All three cases are required for its eventual closure. F-X294 separately owns the four default/sparse comparison throughput rows in comment6739409618. Case1 requires both F-X291 and F-X294, without treating word-fragment coalescing as a default-run speed repair. All existing failed/unqualified observations, unresolved design decisions and ordinary lifecycle gates remain intact. This is scope registration without delivery credit.

## Approved S96.1 scope decisions

The user explicitly selected the recommended approach for both on2026-11-09: “go ahead with receommended approach for both”.

Q-S961-01 is answered. Use the named45fresh-source contract in F-X289:34F273sources, fiveK1sources, five furniture/rotated sources and the exactA8source. Freeze physical occurrence/font/consumer applicability before qualification. Retain each original per-case criterion and applicable0.5pt bound. Existing F-X288/F-X290 failures still require repair. Permanently disclose that equivalence to the historical50measurements remains unproved. This approves replacement coverage, not a passed test or recovered historical identity.

Q-S961-02 is answered. Repair newly produced comparisons with durable versioned custody, subject to actual Word-save, positive physical binding, source, SDK and public-consumer qualification. Legacy naming or file age alone never causes refusal. Safe legacy read/list/no-op, accept and unrelated comparison remain required when their existing checks succeed. Retain atomic refusal only for destructive legacy operations whose necessary owner or baseline proof is absent. This explicitly amends the demand that every already-saved legacy failure resolve successfully. Preserve every old failed receipt, immediate-input atomicity, original45A/14G obligations except this narrow approved legacy disposition, and the independent Q-A430-28 exception. No candidate format, heuristic or implementation is approved by this scope answer.

These are scope decisions. Feature designs still require semantic closure before approval, claims and implementation. No completed provider or historical release record is reset.

## S96.1 existing-story review registrations

Q-S961-INT-68 and Q-S961-INT-69 register F-X342's producer-attribute lexical corruption and omitted border-property namespace route against its existing acceptance. Q-S961-INT-70 and Q-S961-INT-71 register F-X353's duplicate-copy credit and unrelated-Field spending failures against its existing invariants. Both stories remain pending delivery, with design approval blocked until the actual defects close. CURRENT_SPRINT holds the shared intake dispositions. Counts are unchanged because no duplicate feature row is added.

## S96.1 CLI test intake, Q-S961-INT-72

F-X356 owns the confirmed closed-stdout scheduling race in the existing signature I/O regression. The INT adopts a deterministic no-reader pipe setup, preserving error and publication assertions. The original F-X337 CLI failure and successful reruns remain separate observations. No product regression, implementation or completion is inferred. Independent design, actual discriminator and review remain required.

## S96.1 full styles writer intake, Q-S961-INT-73

F-X357 owns the confirmed, previously unregistered F-X343 outside finding on redundant generated closures in full styles publication. It follows F-X342 and retains producer-byte preservation, required bindings and source accounting. F-X343 still owns physical offsets and marked append eligibility. The INT adopts the bounded separate repair under the standing ruling, without baseline changes or completion credit.

## F-X337 citation finding, Q-S961-INT-74

Independent microscope pass1 found one documentation nit in F-X337's existing plan: the HLD12 validator citation pointed to unrelated legend text. The INT corrected only that citation to lines5526-5529 with its textual anchor. Independent pass2 reports0defects0smells0nitpicks and authenticates unchanged product, regression and HLD bytes. This finding is registered and closed against existing F-X337, with no duplicate feature or outside scope. Actual prepare, integration and its approved LOCAL provider checkpoint still follow. All final sprint riders remain pending.

## F-X331 microscope remediation, Q-S961-INT-75 to Q-S961-INT-77

Independent code microscope pass1 reports3defects0smells0nitpicks, report SHA-256 `a5d789a5a296052e15b7fb22187c0162475b82c6c14b15c5a341bc317c90efb1`. Its28actual public calls include4passing controls and24wrong semantic outputs across versioned, legacy, formatter and rich merge. Register these against existing F-X331 A12/A17/A18 and the slot-only remap invariant, with no duplicate feature or outside scope. The INT adopts all three fixes under the standing ruling.

| Intake | Cause | Required repair and status |
|---|---|---|
| Q-S961-INT-75 | New word scanner closes at escaped quotes and recognizes only ASCII whitespace | Match the admitted field grammar's escaped quotes/backslashes and Unicode whitespace, keep literal tooltip/TOC arguments unchanged and rename only the actual reference slot. Open, actual assertions and fixed evidence required |
| Q-S961-INT-76 | External-target detection assumes the second word is positional | Recognize a positional target even after options and their values, preserve its external anchor, retain target-first/local controls. Open, actual assertions and fixed evidence required |
| Q-S961-INT-77 | First-argument substring search can match the field keyword after leading whitespace | Locate the actual operand span, preserve keyword/spacing/flags. Pin both new NOTEREF and the explicitly pre-existing REF case, on template and rich routes. Open, actual assertions and fixed evidence required |

The review is `.claude/reviews/F-X331-code-microscope-pass-1.md` in the worker. Independent pass2 must reach0defects0smells0nitpicks before preparation. Source remains unintegrated, final riders pending, and no baseline change or product completion is inferred. Non-template name-retention policy and accepted E2/E2b/duplicate limits stay unchanged.

## Ruby ownership and BOM intake, Q-S961-INT-78 and Q-S961-INT-79

Q78 registers F-X358 for the confirmed core ruby parent and import-text fault, after a fresh Native authoring/import probe and the pinned ISO example reproduced in Microsoft's SDK3.0.1 Ruby reference. F-X345 now follows F-X337 and F-X358, keeping its separate CommonMark output policy. Q79 stays inside F-X343's every-field-publisher physical-offset contract: the related-story legacy form reader still uses short BOM offsets, with actual unmarked success and marked enumeration refusal. The INT adopts both bounded repairs. No repaired-product, schema/native parity or final acceptance is claimed, and no baseline changes. The unqualified formula and styles-length-domain controls are setup corrections, not additional findings.

## F-X358 required properties, Q-S961-INT-80

Fresh public Ruby authoring also omits the required rubyPr and its five mandatory geometry/language children. Actual XML and pinned official SDK3.0.1 generated particles confirm this separate cause inside F-X358's schema-valid-authoring acceptance. The INT registers and adopts its repair with no duplicate feature. Default/materialization policy and exact lower-model compatibility remain design blockers. Preserve complete imported properties and qualified geometry, and declare any required implicit-default delta before review. No arbitrary constants, implementation or native approval is inferred.

## Original formatter callback identity, Q-S961-INT-95

F365owns the actual canonical q-prefix callback Story::Stale fault. Two w callbacks match and resolve, two q callbacks differ only in owner fingerprint and fail original-document lookup, with count/content/path/occurrence correct. This is independent canonical consumer proof with408artifact/358Source guards, not a new success from private composition. The INT adopts original public qualified identity carried through checked physical-owner correspondence, preserving stale checks, Source authority and all final gates. F363 now formally follows this provider as well as F331/F364, with no reverse dependency.

## Staged preparation noncompletion, Q-S961-INT-100

F366owns bounded nested-revision preparation investigation and repair. The exact1815-byte depth31 public rebuild times out in both current F359prototype and its pre-index predecessor. Literal markers narrow the predecessor to Native preparation before TOC scanning or layout. No inner cause or final performance threshold is claimed. F359formally follows F366's actual integrated LOCAL gate. Preserve all Source/resource, supported-input and atomicity contracts. Design and repair remain pending.

## Shared-owner reuse checks, Q-S961-INT-101

F367 owns the separate current borrowed-owner predicate work selected by diagnostic6. Actual normal comparison and alignment return before owner_facts_reusable_by_value is entered without return on block2 in the second serialization. The first serialization's predicate calls return. Preserve the cumulative45-second boundary and unmeasured inner work distinction. The unchanged lower document27d5427f matches canonical source. Adopt bounded repeated-owner handling for design with exact Boolean/refusal/raw/Source/resource behavior. F366 follows F367's independent genuine LOCAL predicate provider completion and retains its full public output gate. No repair, approval, claim, baseline or final performance credit.

## Markdown import error-priority contract, Q-S961-INT-102

Q-S961-INT-102 registers independent F344 contract review S1,0defects1smell0nitpicks, report8fb9df5d. The draft defers raw HTML diagnostics while existing retained-text, event and depth checks run earlier. Its competing-failure priority is unspecified. At current html.rs:610 and:636 the retained-byte check for an original event precedes its immediate unsupported diagnostic. Static input `<b>x</b>abcdefghij` with diagnostics0 and retained_text8 distinguishes an early unsupported diagnostic from a later retained-text failure. No new probe was executed and no shipping regression is claimed.

Adopt the INT recommendation to preserve established failure precedence for unaffected inputs and explicitly specify any necessary changed precedence for the six newly recognized candidate tags. This story owns the narrow documentation contract closure, concrete original-order audit and independent clean re-review, with callable control flow and exact small-limit discriminators. F344 retains actual product, original/fixed assertions, mutants and all consumer/resource qualification. No duplicate implementation, speculative API, broader budget policy, new allowance or waived test is selected. Missing runtime evidence remains pending rather than becoming a passing contract assertion.

Normal design and independent review must resolve supported pairs, unmatched exact candidates, unsupported tags, input/event/retained-text/depth/diagnostic/output bounds and their observable messages/locations. Preserve public combined-diagnostic and atomic template behavior. Keep the sole F344 plan and review records, no second design for that implementation. This new story's own plan records only S1 closure. All final union and F344 implementation gates remain required. Registration is not approval, completion, a Source grant or baseline change.

## Scoped break priority contract, Q-S961-INT-103

Q-S961-INT-103 registers independent F351 contract pass1 S1,0defects1smell0nitpicks, report70bbc68a. The adopted scoped break rule composes with F344 unresolved emphasis at an original resource cut, but its draft lacks a named composed discriminator and mutation. Successful break counts and unchanged F344 priority literals cannot distinguish an eligible buffered break mistakenly classified as a definite raw-HTML drop during failure arbitration. This is a documentation/test-contract gap, not an executed shipping defect.

Adopt the INT recommendation to name heading and table-cell unresolved-emphasis cases with actual parser/range/count premises, a later retained-text cut and a cut on the original break event. The admitted exact br contributes no definite drop, retains original event and byte charges, does not retire the opener, and cannot authorize reading the suffix. Preserve completed-pair positives, noneligible spelling and image-alt controls. A meaningful mutant marks only eligible buffered breaks as definite drops at the cut and must fail the new runtime assertions. Candidate literals and counts remain explicitly unexecuted until F351 proves their premises.

This story owns narrow documentation closure, the sole F351 plan's A4/A5 composed fixture/mutant mapping and independent clean contract/implementation review with affected workflow policy. F351 owns actual product, RED/GREEN, exact source locations, resource/atomicity proofs, every compiled mutation and all original A1-A8 acceptance. F344 retains its entire protected priority rule and runtime obligations. No new parser, quota, API, Source/Field credit, suffix pass, scope reduction, second implementation plan or provider exception is selected. Final Native/Python/CLI/Word/schema/Source/hash49/CI/SemVer/F286/fullverification/review/delivery remain due. Registration supplies no Source grant, approval, product success or completion.

## Plain Markdown gap formatting, Q-S961-INT-104

Q-S961-INT-104 registers independent F344 composition triage D1, report24814633. Actual current writerb6398b97 renders a physical plain-space run between a bold/italic/strike core and an italic/strike code core inside enclosing italic and del spans. The fixed F344 Native importer therefore faithfully changes the gap's direct mark bits0 to6. Exact s weighted seed335/index0 fixture is an actually written/reopened package. Actual compiler0 and child101, immutable artifact0f4560e1 and literal emitted markup distinguish a writer failure from the six-tag importer. The existing gap path discards whitespace-piece marks at markdown.rs1358-1361, keeps spans according to the next core at1399-1416 and emits the gap under them at1511. Old F335 tests/judges filter whitespace and supply no gap-mark proof.

Adopt the INT recommendation to keep plain whitespace gaps outside all enclosing emphasis/strike spans while preserving F203 edge/whitespace-only undecorated behavior, actual internal-core whitespace, F335 delimiter/flanking and physical hard boundaries, F337 code joins and special characters, hyperlinks and accepted field/control/revision owners. Use the existing render_inline gap/boundary mechanism without a new API, module, file, trait or generalized serializer. Do not erase the importer's correctly represented marks, change expected0 to6, filter whitespace or invent a new unsupported source class. Cover zero/one/many gaps, each mark and combination, code adjacency, partial mark overlap, owner breaks and imported/current source fixtures.

Require actual current-source Native writer old/fixed discrimination, focused exact-output and semantic-gap assertions, meaningful compiled mutations, strict scoped gates, HLD10 intent and independent microscope0defects0smells0nitpicks. The complete14space/both-reader/Native import-reexport and every actual whitespace expectation remain final integrated obligations, with original counts and expected characters preserved. Compose this separately labelled writer repair into F344 before qualifying its strict current-writer LOCAL gate. No gate waiver or changed F344 six-tag algorithm is selected. Final Source/Native/Python/CLI/WASM/Word/schema/hash49/CI/three-hostSemVer/F286/fullverification/review/delivery remain due. Baseline49 is immutable, any actual output delta is separately declared and reviewed, never re-recorded.

The VT aggregate failure is separately classified as the existing XML1.0 target refusal, not another defect. Preserve all22800original writer rows, the actual22200completed non-whitespace import comparisons and failed chunk. Static counts leave60package-origin and90VT-free appended rows unqualified, plus450original-VT candidates requiring actual-written/projected per-row classification. A family label alone authorizes no skip, refusal or success. Existing InvalidXmlCharacter11 is asserted only where that actual forbidden code point reaches the Word output. No replacement character, weakened XML admission or blanket540row waiver is selected. F344 owns the remaining importer corpus execution and its unchanged resource/atomicity obligations.

## Compatibility child supervision, Q-S961-INT-107

Q-S961-INT-107 records the existing scripts/sprint_workflow.py compatibility_process supervision defect. Current source90de54ac publishes its primary PID lease only after fallible ps observation at4683-4685, then unconditionally attempts group signals at4698-4707 even after observation failure or an already completed wait. A controlled probe invokes the real current function with mocked Popen/ps/signals: before denied observation no lease exists, cleanup requests TERM and KILL without observed identity, and the final lease still lacks PID/identity. No real child or signal is used by that probe and no wrong-target incident is claimed. A second actual calling-thread observation sees SIGTERM added to the mask at the mocked spawn boundary, then restored in the parent. The child inheritance consequence still requires an actual controlled-child regression.

Adopt the INT recommendation to publish secure primary Popen PID/argv/cwd launch facts before any fallible observer, keep requested group distinct from observed identity, preserve the original caller signal state without adding blocked SIGTERM to the child, and defer parent interruption across the spawn-to-receipt interval without leaking a signal mask. Require fresh exact PID/UID/PGID/start proof before TERM, never signal an already reaped leader, wait at most20seconds after qualified TERM and never send KILL. Unknown identity, surviving descendants or missing actual wait retain an explicit unsafe/unreleased lease and cannot become acceptance. Preserve first errors, existing result/report keys, source/artifact/semantic distinctions and final CI routing. No environment dump or unrelated process/group cleanup.

Use existing sprint_workflow.py and test_sprint_workflow.py only, with controlled fake-process fault cases plus actual owned successful/timeout children, signal-mask/sentinel and finally-wait proof. Extend existing policy test methods with bounded subcases so the mandated256tests/2skips remains explicit. Require normal design/approval/claim, actual old/fixed discrimination, independent contract/implementation passes until0defects0smells0nitpicks and scoped policy/prose/adapters gates. HLD15 CI finite-process supervision is the mechanism owner. No Source/Field/API/allowance/font/layout/hash49baseline change, no remote execution or hosted CI acceptance. Only the original final Q36push/dispatch remains permitted. Registration supplies no Source grant, approval, completion or tag.

## F373 microscope remediation, Q-S961-INT-108 and Q-S961-INT-109

Both newly registered S96.1 finding stories route to the existing running F-X373, which already owns the signal, first-error and timeout contract. No new F-ID or dependency cycle is introduced. D1 requires honoring a parent TERM captured during final persistence after the old last pending check. D2 requires distinguishing an identity-observer TimeoutExpired from the actual case-wait timeout. Adopt both independent recommendations under the standing user ruling, without changing256test methods/2skips or the result/report schema. Safe actual regression RED on Source95319, fixed GREEN and affected full policy are required. Independent implementation pass2 must reach0defects/0smells/0nitpicks before prepare. Microscope1reporta4a3531d is preserved unchanged and its proposed reproducers are still unexecuted at registration. Fullpolicy2PASS does not qualify these uncovered paths.


## S96.1 GitHub intake, 2026-11-16

The user explicitly folds new GitHub work into S96.1. Actual read-only GETs found PR448 at77c101edd5a8394daf9a993aaa0154285cdb7e4d and PR449 ate142eb084acef6cceced782968e824b3139dd423, both open against released maineb980e94. No new standalone issue was found since the prior intake. Bodies, file patches, open inventory and source-supported72row PR448 and complete PR449 mappings are retained in .claude/scratch/S96.1-github-intake-20261116-1. No contributor script, PR merge, message, push, benchmark or product gate ran.

PR448 acceptance maps to F292/F293 and new F374/F375/F376. Preserve F292's source order and accepted imported cardinalities rather than donor re-authoring/refusal changes. Preserve F293's finite span and strict omission/numbering/opaque contracts. The three uncovered defects receive Q-S961-INT-110/F374,111/F375 and112/F376. Existing Issue446 F291/F294 numerical and comparison work remains due. Contributor LibreOffice and partially failing Native/Python gates are not current Word or integrated acceptance.

PR449's30flat/16growing-call guards, routes, no-op/property changes and every residual/disclosed omission map to existing F285/F286/F295/F296/F297/F298/F302/F303/F310 and their actual consumer owners. Preserve F297's current Run.text first-error contract rather than implicitly accepting success beside unrelated unsavable content. F310 already owns invalid XML text refusal. No donor strict expected failure, reduced numerical target, new dependency, Python test file or archive/hash-baseline rerecording is adopted. Adapt contributions after current contract/source comparison and actual scoped proof. Full original performance/memory and final gates remain.

Q-S961-INT-113/F377 separately owns the actual setuid read-only observer protocol defect. It is not another GitHub issue or permission to relax workload ownership. All four new stories are pending design and unclaimed. Exact dependencies, public contracts and risk riders require normal independent closure. Existing reviewed/completed provider states, final debt and delivery ledgers remain unchanged. Original exclusions264/281/377 and Issue381's S97 ownership remain.


## F377 contract launch-order amendment, Q-S961-INT-114

Independent contract pass1 D1 belongs to the existing F-X377 observer lifecycle. Adopt its recommendation under the standing INT ruling: install parent TERM deferral and enter the actual finally-wait scope before Popen, retain the returned child and PID before honoring a stop, and attempt launch persistence before draining that stop. Preserve the earlier persistence error, unblocked child TERM and no-signal policy. Controlled Popen-return and first-persistence callbacks must prove the ordering. Revised contract pass2 reports0defects/0smells/0nitpicks. This is a same-owner acceptance amendment, following F373 Q108/Q109, with no new product F-ID or dependency cycle. Plan approval supplies no implementation or observer acceptance.


## F348 copied-companion regression amendment, Q-S961-INT-115

Independent implementation microscope pass1 finds1defect/0smells/0nitpicks. D1 belongs to F-X348's existing approved copied-note/comment consumer contract. The executed Text-only rich fixtures keep shared companions and do not prove the actual copied companion relationship/identity paths. Preserve those genuine shared controls, all four GREEN functions and twenty qualified public legs. Adopt a bounded public rich DOCX-fragment discriminator that actually copies both notes and comments, renames a same-spelled local bookmark/reference and preserves the qualified relationship anchor through each actual owner table, payload and save/reopen. Record actual old-product RED and fixed GREEN, with setup/refusal failures kept distinct. Use the existing test carrier, preserve all old assertions and product logic, and require independent microscope pass2 after remediation. This is a same-owner regression-acceptance amendment, with no new product F-ID or dependency cycle. The unexecuted mutation controller stays frozen and ungranted until this local gap closes. Full original final gates remain pending.


## Shared selected-story fragment intake, Q-S961-INT-116

Independent F374 contract pass1 and separate source applicability analysis identify an existing shared-importer gap, now F-X378. Copied selected header/footer XML is patched before fresh comment definitions are allocated, and the final map reaches main and notes but not those copied stories. Existing Generic/Python closure contracts already cover the full-shape case. Preserve current partial-count and rich external refusals. Actual Base admission/runtime failure remains unexecuted, so no RED or product result follows the static finding. Register F378 pending/M and make F374 depend on its explicit reviewed/completed provider gate. Native caller/style/cardinality choices remain F374. Sprint capacity is95stories, with no completion-date or resource-threshold change. Full original final gates and immutable49baselines remain.


## Inherited numbering grid-consumption intake, Q-S961-INT-117

F-X379 registers the separately confirmed current span/omission loss of numbering inherited by a paragraph with no direct properties. The renderer emits that marker before ordinary run conversion, so empty text is not empty semantic content. Preserve F293's finite direct domain and strict omissions and F375's rebasing scope. F379 depends on F376's actual current style/settings context provider, with no reverse edge or premature completion. Actual Base/fixed public refusal and marker proof remain unexecuted. Sprint capacity is96stories, with original thresholds, source/resource rules and all final gates unchanged.


## Selected-story style and numbering intake, Q-S961-INT-118

F-X380 separately owns current selected-header/footer-only implicit style and numbering dependency/map loss. The source can have no notes/comments and still lose a nondefault definition during main-only pruning or miss its collision rewrite. This is distinct from F378's newly discovered note/comment closure and from F374 Native caller policy. Preserve all completed F316/F318/F319 results as bounded history. Register F380 pending/M with actual provider overlap to be resolved by design, no implicit edge or implementation credit. Sprint capacity is97stories. Actual admission/RED/fixed semantics and all original final gates remain due.


## Diagnostic outer first-error amendment, Q-S961-INT-119

Actual independent F362 canonical controller pass1 finds1defect/0smells/0nitpicks in its unexecuted9ced proposal. Fallible outer finally lease decoding, hashing or receipt persistence can replace the captured first supervisor exception and prevent its receipt. Root's full read confirms the same unexecuted sibling F348 Base4/Green2 f44 pattern. Adopt separate successor corrections for these existing F362/F348 controller acceptance obligations: retain the exact first exception or actual primary result, collect later observation/persistence failures in ordered supplemental records, attempt durable receipts without requiring every observer to succeed, and keep any such failure disqualifying. Preserve both original proposals, source/helper4c, signal authority, profiles, raw outcomes and all pending gates. No runtime failure or product defect is inferred. This is a same-owner private-controller acceptance amendment with no new product F-ID, framework, API or dependency. Actual independent clean F362 pass2 and Root fullread/authentication/grants remain required.


## Selected modern comment transport intake, Q-S961-INT-120

F-X381 registers the separate current General/Python/internal rich fragment gap for selected commentsIds/commentsExtensible metadata. Source inspection finds comments/commentsExtended selection and fresh paragraph IDs but no selected modern entry or owner-relationship transport, nor an explicit unsupported-modern preflight. Existing relocated modern ownership fixtures demonstrate an admitted construction in source, not an executed importer result. Actual Base admission, first-cause RED and fixed preservation remain unexecuted. Adopt a shared selected-metadata design with consistent comment, paragraph, parent and durable-ID ownership, exact selected payload and unrelated destination preservation, and explicit unsupported/late-refusal policy. Do not silently apply F374's proposed Native-only refusal to General consumers. Existing F292 movement and F318/F319 local results remain bounded history. Register pending/M with concrete provider edges to be determined by design. Capacity is98stories. Original resource, Source, immutable49baseline and final gates remain unchanged.


## Imported property-source contract amendment, Q-S961-INT-121

Independent F376 contract pass1 reports1defect/0smells/0nitpicks. Typed pPr finiteness does not prove that imported docDefaults, default paragraph/base-chain or table/conditional property source lacks opaque root or modeled-child attributes. Adopt D1 within existing F376 A4/A5 and LOCAL context acceptance: choose a bounded authoritative selected-source/current-projection rule from existing modeled_xml, source_xml and raw_xml carriers before approval. Distinguish same-typed clean and opaque sources, retain when proof is unavailable, preserve ordinary same-source positives and evaluate actual typed edits after import. Specify selected physical occurrences and namespace-only wrappers. No general XML interpreter, F293 policy change, new product F-ID, implementation result or provider completion follows this same-owner amendment. F379 remains blocked on the actual approved and completed F376 LOCAL provider.


## Diagnostic inner first-error amendment, Q-S961-INT-122

F348 successor preparation exposed the retained stage() lifecycle at base4-green2-controller-proposal2/controller.py:399-401. After capturing the original helper exception, unguarded log/lease hashing can replace it. A later SUMMARY persistence error also lacks a supplemental record when an earlier error exists. Root inspected and adopts a separate metadata successor correction within existing F348 diagnostic acceptance: independently bound each fallible post-stage observation and summary persistence, retain the exact original exception/result, append later failures in order and keep every such failure disqualifying. Preserve the binding-only Base5 proposal and prior actual runtime unchanged. The actual Base4 attempt had no injected hash/persistence fault, so its setup-failure outcome is not relabelled or invalidated. Require exact-diff review/authentication and bounded controlled failure cases before a new real execution grant. No product defect, Source change, new F-ID, framework, helper change, status transition, runtime acceptance or dependency completion follows this same-owner amendment.


## Selected-story roster provider edge, Q-S961-INT-118

The F380 design selects F378's concrete actual source-owner roster, including selected header/footer XML before pruning. Adopt F380 to F378 as a formal completion edge, requiring its explicitly approved physical roster LOCAL observations and integrated source ancestor before claim. No story status, Source implementation or provider completion changes. F374 also remains dependent on F378.


## Selected modern-map provider edge, Q-S961-INT-120

F381 design consumes F378's actual selected-comment roster and the original single allocator-produced comment and paragraph maps. Adopt the concrete F381 to F378 completion edge, no F380 edge. F378 retains exact ordinary-map spelling/content/order and actual source-part identity, with physical coherence assertions in its genuine LOCAL. F381's separate modern case-qualified view must not change that provider's existing ordinary policy. Actual main-part relationships remain distinct from comments-definition ownership. Neither draft contracts nor map descriptions qualify completed source/provider acceptance.


## Provider-readiness metadata amendment, Q-S961-INT-123

Independent F379 contract pass1 reports0defects/1smell/0nitpicks. Adopt S1: reconcile its Q121 row to the actual independently clean and approved F376 contract, retaining actual completed LOCAL/integrated source as the claim barrier. This same-owner metadata correction changes no F379 mechanism, Source, acceptance threshold, provider completion or final gate. Require independent pass2 before approval.


## Selected story allocation-prefix amendment, Q-S961-INT-124

Independent F380 contract pass1 reports1defect/0smells/0nitpicks. Adopt D1 within existing F380: initial union seeding can reserve a header-only AMerge1 and move the old body A conflict from AMerge1 to AMerge2, while interleaved new numbering definitions can consume old IDs first. Choose a concrete existing-helper prefix/suffix sequence that retains actual old closure, allocations, maps and source results, then allocates genuinely new selected-owner dependencies against completed results. Join maps without replay, cascading replacements or transitive dependency loss. Add literal AMerge1 and interleaved abstract/instance predicates within the existing24rows. Actual Base/fixed proof remains unexecuted and independent revised contract review is required. This same-owner contract amendment changes no product Source or completed result.

F374's concrete Native selected-story semantic contract also consumes F380's actual style/list publisher, so adopt F374 to F380 alongside F378 under Q110/Q118. F380's approved genuine LOCAL must actually pass the Native24row aggregate, same-input installed Python, relevant old-map/reuse/first-error controls, meaningful restored mutants, scoped/HLD and clean independent implementation review, followed by integration as the consumer Base ancestor. The full final risk/oracle ledger remains pending. No provider completion follows draft/review metadata.


## Copied comment namespace intake, Q-S961-INT-125

Actual independent F348 two-attempt escalation reports1defect/0smells/0nitpicks: ordinary comment-entry transfer and temporary serialization can lose the source part-root namespace context. Register separate F-X382 pending/M. Base5 actually proves a copied comment relationship-labelled hyperlink has no recognized qualified Relationship ID after label/order assertions, but saved XML was not dumped. Literal removed versus unbound attribute and the exact intermediate failure remain unobserved. Source composition independently supports the namespace defect. Retain both unqualified runs unchanged, never count them as copied-anchor RED. Adopt bounded namespace-lifetime repair and root-only/alias/shadow/opaque raw-byte/model/own-relationship qualification under F382. Do not patch it incidentally in F348 or add a blanket declaration ignoring actual scope.

F348 may separately qualify an actually locally namespace-closed copied-comment anchor witness after this actual independent escalation, preserving every ID/own-relationship/order/payload/held and saved/reopened assertion, original20legs and the root-only F382 witness. Require a Source assessment and bounded actual premise check retaining generated bytes before a new old/fixed batch. No third guessed assertion relaxation or unchanged retry. Capacity is99stories with original Source/resource limits, immutable49baselines and all final gates unchanged. No Source, runtime, approval, provider completion, baseline repin, push or tag follows registration.


## Fixed-premise finalization amendment, Q-S961-INT-126

Actual independent F348 fixed-premise controller pass1 reports1defect/0smells/0nitpicks in the unexecuted63bb proposal. Its new fixed-only main always raises on TERM during final evidence work and restores the original handler before final SUMMARY persistence, risking replacement/loss of retained first cause and stop disposition. Adopt a separate metadata successor that keeps the capturer through final observations/persistence, defers TERM during finalization, honors pending stop without replacing an earlier exact exception/trace and restores handler/mask only at the proper final boundary. Preserve unblocked TERM in any actual child, existing4c helper, Sourcewrite=false, fixed-only/nooldflip and all artifact/raw qualification boundaries. Preserve the original unexecuted proposal and require bounded controlled finalization cases plus fresh independent review before a runtime grant. No actual signal/runtime defect or product F-ID/source change is inferred. This same-owner private-controller acceptance amendment supplies no copied-premise/RED/GREEN result.


## Diagnostic persistence first-cause amendment, Q-S961-INT-127

Actual independent F362 canonical controller pass3 reports1defect/0smells/0nitpicks in the unexecuted ee5860fa proposal. Its private record primitive can replace an earlier write/fsync exception with a later close exception. INT adopts the recommendation within the existing F362 controller acceptance contract: retain the exact first exception object and saved traceback through close, record a later close fault independently and preserve exclusive fresh paths, full-write/fsync behavior, bounded terminal attempts and failed-durability qualifications. Preserve the failed proposal. Require exact-function synthetic clean/close-only and write-or-fsync plus close deciders and fresh independent review of the frozen successor before execution. This is a same-owner private-controller amendment, with no new product behavior, source repair or runtime failure claimed. Check the corresponding F348 successor primitive for the same concrete path before granting its execution. All prior Source, raw, artifact, process ownership and final gates remain binding.


## Copied-anchor controller ownership amendment, Q-S961-INT-128

Actual independent F348 Base6/Green4 controller pass1 reports1defect/0smells/0nitpicks. The unexecuted proposal sets mutation/incomplete ownership before its truncating open succeeds, allowing a failed initial open to grant later restoration authority over an unrelated hash. INT adopts the same-owner private-controller correction: acquire ownership only after the actual successful open, preserve earlier valid owned state across a later failed restoration open, and refuse foreign drift after an initial failed open without a second truncating open. Retain genuine partial-write recovery, exact first exception/trace, fixed restoration, unblocked children and all Source/artifact/raw qualification. Preserve the failed proposal. Require bounded unchanged/foreign failed-open and genuine partial-write restoration deciders plus fresh independent successor review before execution. This amendment supplies no actual Source failure, copied-anchor RED, all4GREEN or product completion. All original S96.1 gates remain due.


## Row-boundary setter discriminator amendment, Q-S961-INT-129

Actual independent F375 tests-only Source pass1 reports1defect/0smells/0nitpicks. The parsed row-control fixture exercises private helpers, while the six span/omission setter directions and saved rows currently have raw markers only. INT adopts the correction within existing approved A5: carry finite admitted empty controls through actual span and both omission round trips, with affected leading/intermediate/terminal boundaries, control raw ordinals, coalescing/insertion ties and serialized order/payload. The saved-row route must prove the same control contract. Preserve all existing tests/product bytes, grammar-premise checks and F293 admission/first errors. Freeze a separate tests-only successor and obtain fresh different-author Source assessment before compile. No setup/refusal or missing API may count as semantic RED. No product-source fix, new grammar/API/module, runtime acceptance or completion follows this amendment.


## Mutant manifest admission amendment, Q-S961-INT-130

INT actual runtime admission authentication finds one mistyped65character latest-manifest constant in the unexecuted F348 mutant proposal2. The actual authenticated190member manifest SHA256 is 6f0f877b74197194933df72252216c853aa72413d805efb4872c0ecee859c975. Adopt the same-owner private-controller correction in a separate immutable successor, preserving all semantic variants/classifiers, Source restoration and current-output authority. Compare the actual manifest bytes and Root authority before freezing and obtain fresh independent review plus Root authentication before execution. Preserve the original proposal and actual Green4 evidence. No product finding, mutant kill, runtime failure, status or completion is inferred.


## Diagnostic production closure amendment, Q-S961-INT-131

Actual independent F362 combined Source pass1 D1 reports that native.publish.tail precedes native.produce.after in the unexecuted Source3 export. INT adopts the same-owner diagnostic correction: close the production interval before the Native tail marker, then retain the unchanged immediate installation tail call. Preserve original compose/repeat/finish, installation and first-error order. Do not weaken the offline protocol or infer a product failure. Preserve Source3 and require a distinct frozen successor, full inverses and fresh independent Source assessment before compiler authority. Full F362 remains draft with all original gates pending.

## Diagnostic replay closure amendment, Q-S961-INT-132

Actual independent F362 combined Source pass1 D2 reports that expanded.publish.before precedes replay.final.after in the unexecuted Source3 export, crossing sibling intervals. INT adopts the same-owner diagnostic correction: close final replay and its own pending selected-tail before opening expanded publication. Preserve the original replay call, outer question-mark and publication statements. Do not relax stack matching or fabricate a successful event stream. Preserve Source3 and require the distinct frozen successor and fresh independent Source assessment. No runtime, provider or feature acceptance follows.


## Row-boundary test API correction, Q-S961-INT-133

Actual F375 Base1 session48713 stops at check101 with three E0599 errors in new Native test namespace-resolution calls. No selected runtime or semantic RED was reached. INT adopts the existing-owner tests-only correction to the pinned quick-xml0.41 resolver API, preserving all qualified namespace assertions, fixtures, operation matrix and product/old-test bytes. Preserve the failed run and Source2, freeze a distinct Source3 with exact three-call inverse and obtain independent assessment plus new guarded execution before Base admission. This is a local test defect, not a new product behavior or acceptance waiver.


## Diagnostic staging protocol amendment, Q-S961-INT-134

Actual independent historical F362 controller pass1 reports1defect/0smells/0nitpicks in the unexecuted classifier: successful final.reopen can bypass its mandatory staging envelope, and an already selected consumed-self return can admit unrelated new work before caller closure. INT adopts the coherent same-owner state-machine repair. Require actual staging entry, completed preparation and exactly one forced/normal branch before successful final.reopen closes. After branch selection admit only its declared caller closure or legitimate failure propagation, with unrelated installation/work yielding UNKNOWN. Do not weaken the protocol, edit Source4 or relabel the fixed historical Err. Preserve controller5 and require separately frozen successor, fresh independent assessment and actual discriminating C13/C14/C15 controls alongside all other declared controls before a runtime grant. Full F362 stays draft and historical-only triage supplies no current-canonical/provider/final credit.


## S96.1 authenticated GitHub scope, 2026-11-17

INT registers ten new pending, undesigned/unclaimed stories under Q-S961-INT-135 through144 from the frozen .claude/scratch/S96.1-github-intake-20261117-1 packet and its HANDOVER-ADDENDUM-1 correction. Root authenticated463members,55Git blobs,60exact files and23source pins with661checks/0errors. The tracked source snapshot is095acd3f with two explicitly recorded untracked reviews, reauthenticated atc73b1259, not a clean-snapshot claim. Donor test/timing/Word/independent-review/gate claims remain unverified at their exact heads. No current semantic RED, native failure, source implementation, mechanism approval, push/merge/issue closure or final acceptance follows registration.

PR450 d3c5dc4e, PR4515f4298ff, PR4523513f67c and PR454b2d89422 target released main eb980e94. PR451 inherits449, and452/454 inherit450. I01-I06 retain complete stack/file/body coverage without duplicate adoption or dependency edges. PR448/449 unchanged heads and prior intake remain authoritative within their own scope. Source citations below refer to the pinned canonical input and require current repinning during design. Each new story has provisional size, regression gate and no formal dependency at registration. Actual provider edges require concrete design rather than donor stack order. Normal design, independent contract, claim, actual test-only Base discrimination, implementation, mutants, independent microscope to zero defects/smells/nitpicks, scoped HLD checks, integration and final union remain required.

Original exclusions Issue264/281/377 and Issue381's S97 ownership remain. Issue447/F309, Issue446's full owner union, Issue445/437 performance owners, Issue430/F287 and Issue424/F288 are not closed or replaced. The inaccessible historical0.16.4pair reportedly succeeding in0.17.0 is an unverified disclosure, not a new current defect or synthetic pass. Producer-renumbered bookmark ambiguity remains refusing, no automatic bookmark stripping. ignore_fields retains left-biased cached results including NUMPAGES and compares the declared projection. Character Unicode-scalar output shape remains selected, scalars are not graphemes. Donor Character compaction is UNSELECTED and is not classified as a new F291 bug.

All87intake rows remain accountable in the registration record. C20-C22, P21, N15-N20 and B13-B18 include supplementary or failed/partial donor gates and missing controls, not acceptance. compare(...).is_empty() is diagnostics emptiness, so new tests must independently inspect actual story_revisions and literal physical owner/story/cell/link/marker destinations. Actual Word/Character/Run, default-versus-Run and applicable ignore options remain explicit. Contributor counts,16xfails,3lib/5integration/61Python failures, missing tools and earlier-revision results cannot waive complete current suites or the one authorized final hosted push/owner_compatibility=false dispatch.

Original numerical/resource/final contracts stay exact: strict79flat and5linear, both407protocols, Issue437A282-1/2/3 and Issue445A283-1/2/3/4. Keep25/100 six-run flat large<=1.5*small+5ms with original fresh-sample/minimum rules,250/1000 linear large<=5*small+5ms and actual work<=5*small with no additive count allowance,407mean-of-three plus cold/warm median-of-seven large<=3*max(small,1ms), all three Issue445setter results and same-build Linux Python/CLI<=1.2 including unmet case2. Keep the full F276seven routes/21inputs/213rows/2130paired samples/84untimed chart observations and uncapped Markdown report. Original four Issue446dense/sparse rows, unfavorable samples and exact clocks/subjects/order remain. No new RSS/latency ceiling, source credit, guard elision or normalization of mandatory state follows. Immutable49hash entries, seven samples, actual installed/typing/SDK/Word/WASM/security/archive, F286finalNativeAll/PythonAll/RSS/timing, three-host SemVer/F321 and full verify/review/close gates remain.

The exact new rows and existing-owner riders are defined in docs/hld/14-development-backlog.md, authenticated GitHub scope 2026-11-17. Existing completed providers stay completed. Any needed new code beyond their completed scope requires a separately registered successor before claim.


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


## Metadata first-error publication, Q-S961-INT-284

Root source inspection finds that the unexecuted F354 M1 inverse metadata helper at /private/tmp/s961-f354-restart68-m1-inverse-preparation1/APPLY-M1-INVERSE-METADATA1.py.txt:36-38 formats and prints a later close error before rethrowing the retained first error. If that repr or stdout publication raises, its new error escapes instead of the original write object and saved trace. This is a static handler counterexample, not an observed Source write failure or a new product defect. Previously completed normal-path metadata/runtime evidence remains attributed and unchanged.

INT registers this S96.1 remediation under F-X354 and adopts protected first-error ownership with retained actual later objects and origins before any fallible description/publication. A failing diagnostic must never replace the original first error or turn an unknown close into success. Preserve the whole first inverse proposal and all prior evidence. Author a distinct successor with exact changes and meaningful old/new discriminators for bodyE, later closeR and representation/publicationG, alongside a genuine healthy write. Actual close-return versus injected post-close failure must be labelled truthfully. Require a different source/control assessment and exact Root authority before any helper/control or inverse execution. Do not test by modifying the real Source/Target, fabricate Root grants, weaken unknown-resource handling or rewrite old successful reports. No new inverse grant exists. Current private Source remains M1c427, with fresh healthy restoration still pending. Registry now throughQ284, nextQ285. All111formalfeature states and final gates remain unchanged.


## Controller description-fault custody, Q-S961-INT-285

Independent current Source8 error-custody assessment0be300a8 reports1defect,0smells,0nitpicks. At /private/tmp/s961-f387-characterization-proposal8/controller.py:392-393, actual formatterG is caught and replaced by unavailable text without retaining its actual object, saved origin or phase. Real stage supervisor/finalizer/controller/persistence paths call this owner. This violates the retained later-fault contract, not merely an unperformed runtime gate. No actual formatter failure or earlier failed Source8 invocation is asserted.

INT registers this S96.1 F-X387 repair and adopts rawG ownership before fallback representation, with originalE/savedtrace unchanged and no recursive description of G. Preserve whole frozen Source8 and all finite source/syntax history. Author a distinct Source9 with complete current-reference/namespace reconciliation and meaningful healthy, originalE-plus-descriptionG and laterR-plus-descriptionG companions. Exact keeper fragments, if used, qualify only that actual body in its declared lexical fixture, never whole main or Root provenance. Preserve normal stage-to-controller propagation handling, no unsupported second alias defect or framing claim. A separately raised sameE at an independent later frontier remains a future discriminating control obligation. No Source8 rewrite, Source/Target actor, control, application or Cargo authority follows. All34/48/3/26,20/45/extra3, wrapper, mode, ParentMonitor/OS/C2/provider/product/final debts remain. Registry now throughQ285, nextQ286.


## Complete packet guards and current callable inventory, Q-S961-INT-286 and Q-S961-INT-287

Independent Native17 bootstrap source assessment41c10ada reports1defect,1smell,0nitpicks. Q286 records incomplete live packet authentication at /private/tmp/s961-f387-characterization-controls-proposal17/native_monitor.py:666-673, case_carrier.py:195 and run_controls.py:191. All three omit declared directory membership and frozen directory rows. The monitor also omits full frozen physical file rows, admitting same-byte substitutions. This is a source counterexample, with no executed adverse control or runtime qualification asserted.

INT adopts one complete physical packet contract across all three current consumers, with exact file and directory membership and applicable full rows. Any historical pre-seal root timestamps require an explicit fresh observation, never a general directory waiver. Preserve first/later error custody, unknown-resource holds and all old packets. Actual same-byte substitution, extra/missing empty directory and directory-row controls remain due.

Q287 records stale current callable names in BOOTSTRAP-CONTROLS17.json:236 and :362. Current B11-B17 must identify actual native17_fault_unit and B18-B21 actual native17_occurrence_unit. Verify every current callable against its operative program. Stable case IDs and predecessor history remain unchanged.

Native17 is frozen and its nonzero report cannot authorize caller construction. Repair in a distinct successor and require another independent full source pass before any caller consumes a clean report. Source9's separate Q285 contract must remain explicit. No candidate parsing, execution, new authority, product acceptance or formal feature status change follows. Registry now throughQ287, nextQ288. All final gates remain pending.


## Live GitHub intake refresh, 2026-11-18 23:42 UTC

Actual read-only refreshc70e4a/session94304/final44a5a4 exited0. All four inventories match the preceding refresh, with12true open issues,6open PRs and237all-state PRs. No issue body, comment count, tracked issue metadata or open PR head changed. Issue455 remains registered under F-X394/Q282 with its full saved body and comment contract. No new story or scope expansion follows this unchanged inventory. All existing acceptance mappings, exclusions and S97 parking remain.

The complete new inventory, comparison and fetch script are saved in .claude/scratch/S96.1-github-intake-20261118-2/REFRESH5 with a separate save manifest. The first sandboxed attempt could not connect to api.github.com and is retained separately from the successful network-enabled fetch. No remote comment, issue modification, merge, closure, push or dispatch occurred. Formal feature states and final evidence debts remain unchanged.


## Q286 continued invariant in Source9

Independent full Source9 source assessment5736bb49 reports1defect,0smells,0nitpicks. Extend existing Q286 to /private/tmp/s961-f387-characterization-proposal9/apply_same_tree.py:192, controller.py:207 and input_binding_controls.py:246. All three active readers omit declared directory membership and physical directory rows. Existing complete file checks remain valid and must be preserved. Genuine Base actor checks do not authenticate the separate packet tree. No new finding ID or runtime failure is asserted.

INT adopts exact complete packet directory authentication in a distinct preserved Source10, including coherent fixture producer schemas, explicit separately measured root treatment and discriminating empty-directory/row controls. Native18 does not repair frozen Source9. Q285 is source-addressed in its narrow keeper only, with eight actual UNIT rows and whole-main adverse qualification pending. The nonzero Source9 report cannot authorize application or bootstrap execution. Preserve the original packet and all history. Formal statuses, source actors and final gates remain unchanged. Next finding remainsQ288.


## Bootstrap descriptor and fault custody, Q-S961-INT-288 and Q-S961-INT-289

Independent Native18 source assessment37c92f52 reports2defects,0smells,0nitpicks. Q288 records that case_carrier.py:52-63 and :186-201, run_controls.py:49-60 and :183-198 relinquish returned descriptor ownership after an actual raised close, without confirmed closure or a live unknown-owner hold. ordinary_child.py:27-38 and :90-96 share the invariant. Monitor containment starts later and cannot protect these preflight consumers. This is a source counterexample, not an executed failure.

Q289 records that carrier:59-62, dispatcher:56-59 and ordinary_child:34-37 can discard actual later closeR and attachmentG when fallible exception-attribute publication fails. ordinary_child:94-95 additionally reduces R to text and suppresses description/publicationG. Keep each actual object, saved origin and phase before any fallible description or attachment, retaining repeated same-object occurrences separately. Raw occurrence ownership and unknown-FD containment are separate requirements.

Root extends both findings to identical active Source10 close_input consumers at apply_same_tree.py:49-60, controller.py:64-75 and input_binding_controls.py:103-114. Root also inspected the application write_exclusive:300-323, controller record:289-311 and controller terminal attachment:550-556. These active plain close/publication paths require the same protected ownership and occurrence audit. This is an additional Root source observation after report531d3063, not a rewrite of that independent report's0defect verdict. Wider unperformed main/lifetime gates stay explicit.

INT adopts complete repair of applicable preflight/read/directory/write/archive/final publication consumers in distinct preserved Native19 and Source11 successors. Allocate returned-handle tickets before later fallible observation, retain actual first/later origins before reporting, mark close returned only on actual return, and hold every unknown owner without ambiguous close retries or process-exit credit. Keep the trusted entry noncircular. Meaningful healthy, E-plus-R, attachment/descriptionG and same-E controls require source review and separate genuine authority. No invented Root proof, candidate execution, caller construction or runtime acceptance follows. Q286/Q287 remain source-addressed only and all actual gates remain due.

## Current source-review instructions, Q-S961-INT-290

Independent Source10 assessment531d3063 reports0defects,1smell,0nitpicks. ROOT-PRELAUNCH.md:20, PROTOCOL.md:34 and ADVERSE-CONTROLS.md:49 incorrectly identify the consumed current review as pass9, while actual apply_same_tree.py:542 requires pass10. INT adopts coherent current instructions and measured consumer bindings in the preserved Source11 successor. Historical findings and intentional logical protocol identifiers remain historical. Prefer one accurate current contract reference over another stale copied pass label. Do not repin the consumer to an old report or claim this nonzero report clean.

Registry now throughQ290, nextQ291. No formal feature state, product acceptance, remote write or final gate changed.


## Restored M1 and 2026-11-19 intake checkpoint

Actual M1 inverse81b551/session45243/final13f3e4 exited0, receiptf4e88bae. Native returns to healthybf1, all5337peer files and146directories unchanged, with both mutant binaries and beforeimage preserved. Root read and requalified all5338current rows and adopts only this source epoch ind7941565, catalog19bcfac0. Fresh check2c3a4c/session14628/finalfec499 and combined build203d1f/session89833/final7603c5 passed. Four exact selector discoveries and four healthy bodies passed under separate authority. Body result6ece88b2 preserves actual waits and full output. Generic stderr matches the previously observed FX211 family, with exact independent correspondence still to be assessed. Both fresh healthy artifacts are preserved incustodyea9c15b8. Independent M1 restoration assessment is pending, no finite-cycle or fullR/A acceptance inferred yet.

Read-only GitHub refreshc35c4a/session68039/finalb1f9b4 at2026-11-19T00:28:30UTC matches all previous inventories. Counts remain12true open issues,6open PRs and237all-state PRs. The additional complete all-state PR comparison also has no changes. Saved supplement REFRESH6 lives in the existing intake packet with its separate manifest. Issue455 remains F-X394, and all acceptance mappings/exclusions/parking stand. No remote mutation, formal state change, baseline recording or final gate follows.

Cleanup eligibility checks found no rdocx-named or rdocx Compose-labelled containers/volumes. Remaining workers are active, blocked or held and the sole private build Target supports the ongoing mutation campaign. No eligible cache or worktree was removed and no physical reclamation is claimed. Non-rdocx Docker and held-tree contents were untouched. Reported free space is597GiB. Permanent75 manifest3ce5c422 preserves13967files1427791603B, predating the current Source10/Native18 and M1 restoration work. New evidence still requires its own later custody checkpoint.


## Independent M1 restoration and scoped cache retirement

Independent F354 restoration assessment3a65188a reports zero defects, smells and nitpicks. Root read the complete report and adopts only the reached M1 negative plus exact same-source inverse and four fresh healthy positives in bc557efc. The complete 5338-file and 146-directory correspondence, actual check/build/discovery/body terminals and both fresh healthy copies are independently verified. The earlier mutant's later loop iterations remain unexecuted. Full mutation, R1-R4/A1-A9, formal design and sprint acceptance remain pending. No new mutation or execution is authorized by this finite adoption.

After that adoption, actual cleanup20dcfa retired six obsolete M1 incremental generations, 788 regular cache files and 2570359949 logical bytes. All twelve epoch locks were held exclusively, no owned Cargo or body session was active, and each latest incremental generation was retained. The incremental directory's reported allocation changed from5457368KiB to3855668KiB. Both actual fresh binaries were rehashed before and after and remain exact. This is a scoped disposable-cache retirement, not Source, artifact, baseline, custody or whole Target deletion. Filesystem physical reclamation is not inferred from logical bytes or du. No Docker object or worktree was removed. Held-tree contents and unrelated Docker remain untouched.

Permanent checkpoint76 manifest4c438184 verifies14184files1891573163B, including frozen Source10/Native18, F394 revision5, M1 inverse/restoration evidence through the pending-review boundary and policy11. Its immutable boundary precedes this later review/adoption/cache retirement. Source11, Native19 and the next F394 design revision remain active and excluded. Registry remains throughQ290, nextQ291, with all formal feature states unchanged.


## Optional block facts must not repeat live work, Q-S961-INT-291

Normal F394 design-author inspection identifies a new static contract defect in the authenticated revision5 beforeimage, SHA dc4d0b7c. At /private/tmp/s961-f394-revision6-author-evidence1/F-X394-design-revision5-before.md:324-345, proposed current_block_facts performs mandatory live obligations before returning Ready or ReplayRequired. Lines369-371 then direct the caller to execute the old producer on ReplayRequired. A late optional-fact decline can therefore repeat current admission, private work or another effect at the same occurrence. This is a draft-contract counterexample, with no candidate implementation or observed runtime failure.

INT registers Q291 under F-X394 and adopts a side-effect-free optional fact lookup plus exactly-once substantive consumers. Decide a missing offer without performing parser, writer or private effects. The actual consumer still returns its real bytes or owners even when no reusable fact can be produced. A later actual failure remains its original error, never a signal to replay the whole producer. Preserve the exact beforeimage, every existing acceptance row and all live error-order obligations. Concrete full writer cuts, typed cold-host association, work bounds, structural selection and public latency qualification remain separate blockers. This correction is normal design work, not an independent clean review or approval. All formal feature states remain unchanged. Registry now throughQ291, nextQ292.


## Q288 and Q289 continued at extra3 containment

Independent complete Source11 assessment07a1afd2 reports1defect,0smells,0nitpicks. At /private/tmp/s961-f387-characterization-proposal11/input_binding_controls.py:767-772, failed known-fixture mode restoration sets unknown state. Qualification at:687 and:807 reaches the unguarded sleep hold at:812. A real wait fault can unwind that frame and lose its actual occurrence and unknown-owner custody. This continues Q288/Q289, without a new ID or claim of an executed fault. Other explicit current holds were independently inventoried and use guarded containment.

INT adopts a preserved Source12 repair that retains actual extra3 state, tickets, restoration history, first/later objects and every reached wait/diagnostic origin in a non-returning guarded hold. A failed wait must not release unknown ownership, retry an ambiguous close or prove repaired mode. Keep all existing source and driver obligations. The nonzero Source11 report grants no execution or source acceptance. Q291 remains the separate F394 draft-contract correction, with next findingQ292. Formal states and final gates remain unchanged.


## Bootstrap final error transport and publisher operands, Q-S961-INT-292

Independent Native19 full-source assessmentb017fae5 reports1defect continuing Q289,1smell and0nitpicks. At /private/tmp/s961-f387-characterization-controls-proposal19/native_monitor.py:1620-1623, fatal bootstrap-control export constructs list(events) and assigns first.worker_bootstrap_control_events before the original first-error rethrow. An actual attachment/allocationG can replace E and escape without raw acquisition. This extends Q289 to that active monitor finalizer, with no observed runtime failure or new resource-release claim. INT adopts protected actual campaign-owner acquisition before optional export, retaining original E/origin and reached G/origin without recursive description or successful-export credit.

Register Q292 for case_carrier.py:350-355: publish accepts owner and monitor operands but uses neither, while callers at:408 and:412-415 still pass them. INT adopts removing the two unused parameters and reconciling actual callers. The summary's separate owner.document() consumer is real and remains intact. This does not restore missing writer controls or broaden classifier4. Preserve whole Native19 and caller6 before a distinct Native20 source repair, and bind actual frozen Source12 only after it exists. Different clean source assessments remain required before caller construction or execution.

Source12 and M2 metadata preparation currently occupy the two source-writer lanes. Native20 may preserve history and prepare metadata first, but operative edits wait for a released lane. All missing drivers and actual qualification remain in S96.1. Formal states and final gates stay unchanged. Registry now throughQ292, nextQ293.


## Keeper baseline predicate, Q-S961-INT-293

Independent Source12 full-source assessment0b9e9bc2 reports1defect,0smells,0nitpicks. KEEP-UNIT-CONTROLS.py.txt:35-37 authenticates a current OLD controller row, then requires a path missing PREDECESSOR11. The actual ROOT-KEEP-UNIT-GRANT.template.json:51-58 correctly pins the existing preserved pre-Q285 controller through PREDECESSOR11/PREDECESSOR10/PREDECESSOR9/PREDECESSOR8. No valid future grant can satisfy both checks and reach the eight units. This is a static consumer/input contradiction, not an executed failure.

INT registers Q293 under F-X387 and adopts one authoritative current baseline reference shared by carrier, input contract and template, with exact whole-source/span/byte qualification preserved. Do not remove subject authentication, use an already repaired OLD, create an alias or fabricate history. Repair in preserved Source13. The extra3 Q288/Q289 repair is independently source-addressed in the inspected paths, with all actual qualification pending.

Native20's independent assessment7f0d7b30 reports zero defects, smells and nitpicks within its declared partial source scope. Root read its complete report. Stop that clean pass. It grants no execution or acceptance of Source12's nonzero report. A distinct Native21 must bind actual Source13 coherently and earn its own applicable independent source assessment before caller construction. All required drivers, resource, Base/application, provider and final gates remain pending. Registry now throughQ293, nextQ294, with111formal feature states unchanged.


## Finite M2 runtime and current intake checkpoint

Independent F354 M2 runtime assessment8dbdc1d1 reports zero defects, smells and nitpicks. Root read the full report and adopts only the intended numeric rejection and two passing Native companions in1d88fe98. Actual metadata applicationbc0caf/session83207/final1d2e4a preserves every5337peer and146directory, catalog48820ede. Check0c8db8/session9481/final47b8b6 and build40943a/session79524/final607932 passed without compiler diagnostics. Three exact discoveries precede the body grant. Actual body5bca13/session28473/finalcc6540 has matrix101 at108360 left2/right0, lexical0 and generic0 with exact retained FX211 stderr. The first six canonical Footnote combinations complete. The first q-only/nonempty/no-prolog case fails before current-row append/XML. All later q and Endnote matrix rows remain unexecuted. Regression was built and preserved but no Regression body ran.

Both current mutant binaries are preserved under custodyf36a0b0a,439630776bytes. The separate exact inverse and fresh healthy restoration are pending. Source preparation of that inverse is active, with no actual inverse AUTH or grant. Wrapper5, global lifetime, full mutation/R/A and formal feature approval remain unqualified. Source13 and Native21 are frozen and under independent review. They have no execution or caller authority.

Read-only GitHub refreshdfa3f8/session92357/final963b2f at2026-11-19T01:44:17UTC remains unchanged, including the complete all-state PR comparison. Counts remain12true open issues,6open PRs and237all-state PRs. Saved REFRESH7 is a separate manifest supplement in the existing intake packet. Issue455 remains F-X394 with its full contract, and all prior mappings/exclusions/parking stand. No remote mutation, formal feature status change, baseline recording or final acceptance follows.


## Clean current source pair and caller source handoff

Independent Source13 assessment4424059b and Native21 assessment7c2dd5dc both report zero defects, smells and nitpicks within their declared source scopes. Root read both complete reports and accepts the current source pair only for new caller source construction in dispositionc2127553. Q293 is source-addressed by the authenticated shared keeper reference. Native21 retains the reviewed mechanisms through exact whole-four-program namespace/pin correspondence. No confirmation pass is requested for these unchanged completed targets.

Caller8 source construction now uses actual current manifests and reports, preserving its complete predecessor history. Its old caller3 folder is a gap-map/index, with operative trusted-entry predecessors under caller2. No missing caller3 literal or F375 authority may be invented. New actual initial IO, profile and close ledgers, independent actual review/adoption, grammar and finite control grants remain pending. There is no operative caller authority or current runtime result. Source13/Native21 partial scopes and every missing driver, main11/Base/application, OS/C2, provider/product and final gate remain explicit.

Permanent checkpoint79 manifesta466744d verifies14894files1545208599B through the pending-review boundary, including complete M2 negative evidence and frozen Source13/Native21 packets and author/caller histories. These later clean reports and the caller-source disposition require their own next supplement. M2 inverse source assessment is in progress, with no actual inverse AUTH/grant. The current private Source remains M2a6c6. Formal111states and registrythroughQ293/nextQ294 remain unchanged, with hostedpush/dispatch unused.


## Qualified finite M2 restoration and cache cleanup

Independent inverse source assessment04d1d936 and actual restoration assessmentd568fc56 report zero defects, smells and nitpicks. Root read both full reports. Actual inverse b869d1/session33434/final74396c restores healthybf1bc6 with all5337peer files and146directories unchanged, catalog47be755e. Fresh check and33.59second combined build passed. Four exact discoveries and four waited healthy bodies passed, result15d33ee7, with exact known generic stderr1cea08e3. Both fresh binaries are preserved968f77e1. Root adoption3bc567ee qualifies only the reached M2 negative, same-source inverse and four fresh positives. Later mutant iterations remain unexecuted. Public regression is Footnote only. Wrapper5, lifetime/global resources, full mutation/R/A and formal acceptance remain pending.

Actual cleanupb4cd54 retired six obsolete incremental generations,788cache files2595681608logical bytes. All twelve epoch locks were held exclusively and no owned Cargo or body session was active. Six current generations remain, and both fresh binaries rehash exactly before and after. Incremental allocation reported5727180KiB before and3913508KiB after. Physical filesystem reclamation is unmeasured. Docker checks found no eligible rdocx objects. No worktree was eligible. Held trees, unrelated Docker, Source, artifacts, baselines and custody were untouched.

Permanent checkpoint80 manifestd85ef386 verifies233files929958341bytes, including inverse/restoration evidence, the clean Source13/Native21 reports and Root caller-source disposition, and F394 revision7 with its beforeimage. It precedes this later cleanup record. F394 still has B1-B4 blocking. Caller8 and M3 source preparation remain active with no new actual execution. Formal111states remain unchanged, next findingQ294, hosted push/dispatch unused.


## Receipt leaf identity, Q-S961-INT-294

Independent Caller8 assessment be9c0679 reports 1 defect, 0 smells and 0 nitpicks. The complete receipt writers at ROOT-INITIAL-LITERAL.py:333-351 and SYNTAX-ONLY-UTILITY8.py.txt:338-356 qualify only the opened descriptor, contrary to PROTOCOL8.md:35. Renaming the created file and replacing its original leaf can retain the descriptor identity and nlink1 while the intended published name refers elsewhere. Descriptor-only success does not qualify that receipt path. Root read the complete report and exact consumers.

INT registers Q294 under F-X387 and adopts a preserved Caller9 repair in both complete writers. Qualify the actual nofollow leaf through the retained parent against the opened receipt at the declared publication boundary, including final path observation. Preserve actual body E before cleanup R/G, same-handle close facts, immutable input qualification and UNKNOWN-owner holds. No path-only replacement, ambiguous close retry or later Root read may substitute. A different full source assessment must reach zero before actual initial IO. Source13 and Native21 remain unchanged. All runtime, provider and final gates stay pending, next Q295, all 111 formal states unchanged.


## Finite M3 rejection checkpoint and current intake

Independent M3 runtime assessment ba629b42 reports zero defects, smells and nitpicks. Root read the full report and adopts only the two reached numeric rejections and generic companion in d763f4bc. Actual forward receipt 5ea91182 preserves all 5337 peer files and 146 directories. Current private Source is M3 c014dc7b, catalog b21ff21e. Fresh check and combined build passed in 10.23 and 22.41 seconds. Three exact nonempty discoveries precede actual body result dd45d8d8. The matrix fails at its first Footnote canonical nonempty no-prolog count, left 3 versus right 2, before append or XML checks. The lexical body fails its first count, left 2 versus right 1. Later controls and mutant matrix rows remain unexecuted. The generic publisher completes eight combinations with exact known stderr 1cea08e3. Regression was built but not run. Both mutant binaries are preserved under custody 70658b0b. Separate inverse source preparation is active, with no actual inverse authority.

Read-only GitHub refresh 7020f5/session72259/final518c6c at 2026-11-19T17:25:47.713181Z is byte-identical across all four complete prior inventories, independently reconciled. Counts remain 12 true open issues, 6 open PRs and 237 all-state PRs. REFRESH8 supplement ea58fab0 preserves eleven files. Issue455 remains F-X394/Q282 with all prior acceptance mappings, providers, exclusions and parking retained. No remote mutation or new intake scope follows.

Permanent checkpoint83 manifest ff670cab verifies 16122 files and 1496764927 bytes, including full M3 negative evidence and sealed Caller8/author history plus its nonzero report. It precedes the later M3 runtime report and Root disposition. Caller9 Q294 repair and M3 inverse preparation are the only source author lanes. F394 revision8 is a document-only revision with unresolved blockers retained. All 111 formal states remain unchanged, next Q295, hosted push and dispatch unused. Wrapper5, global lifetime, full mutation/R/A, formal design approval and final gates remain pending.


## Native21 actual syntax transcript schema, Q-S961-INT-295

Actual Native21 syntax-only ae3e41/session79352/final79c78d exits0 and compiles all four complete programs, receipt50ac8eaa. Root stored genuine raw evidence under transcript666894f6 using kind EXTERNAL_TOOL_YIELDED_THEN_TERMINAL and launch_request/launch_response/waits. The current unchanged consumer at ROOT-INITIAL-LITERAL.py:591-603 requires launch and EXTERNAL_TOOL_SESSION/final_wait or immediate-terminal schema. The stored file at SYNTAX-TOOL-TRANSCRIPT.json:2-3 cannot satisfy that consumer. Independent actual assessment identified the mismatch while remaining evidence checks passed. This is a Root metadata defect, not an observed compiler or candidate failure.

INT registers Q295 under F-X387 and adopts exact metadata-only reconciliation of the already observed launch and terminal wait to the existing consumer schema. Preserve original transcript and every actual wait, retain truthful returned chunk identifiers, and never invent a tool identity or rerun candidate compilation merely to change JSON layout. A changed independent pass must assess the corrected current evidence before separate Root syntax adoption. Preserve the ended nonzero pass1 as history and disclose any additional clean closure report explicitly. No candidate source or grammar result is rewritten. Source13 grammar, all controls, providers and final gates remain pending. Formal111states unchanged, nextQ296.


## Source13 grammar helper operand, Q-S961-INT-296

Independent Source13 syntax producer assessment31cd726f reports0defects,1smell,0nitpicks. Root read the complete report. In frozen proposal2, SOURCE13-SYNTAX-ONLY.py.txt:486 declares source13_programs(cache,role_map,owner), yet the complete function never reads owner and its sole call at:584 passes it. The outer acquisition at:612 actually owns propagated failures. This repeats Q292's unused-operand invariant in a distinct newly authored consumer.

INT registers Q296 under F-X387 and adopts removal of only the unused owner parameter and call argument in a separately preserved successor. Keep the actual enclosing owner, exact byte construction, complete input authentication and every pending runtime obligation. Bind a different current independent source report in the successor, without relabeling this nonzero pass or creating actors before source0. No candidate compilation has occurred. Formal111states unchanged, nextQ297.


## Finite M4 restoration, current grammar and cleanup checkpoint

M4 inverse source ad657f68 and actual restoration a386ec27 are independently0D/0S/0N, fully read by INT. Exact inverse815419/session83500/final2a21c0 exits0, receipta7450873. Same physical Source restores healthybf1/catalog0669221a with5338files146dirs and all5337peers unchanged. Freshcheck15.18seconds and combinedbuild31.36seconds pass. FreshNative592f9a13/Regression1194c452 precede four exact discoveries and four waited healthy bodies, result3fa5a868. Generic13524byte/360line knownstderr1cea is exact, others empty. Actualcopy0 custody5450f560 preserves both fresh binaries. INT adopts only the reached M4 negative, same-source inverse and fresh four positives in fe7fb6e9. Later mutant loop assertions, wrapper5/global/lifetime, complete R/A closure and formal/final gates remain uncredited.

Caller9 actual happy IO8bdbb1b1, independentactualb9bb3cfb and Rootadoption9494e289 remain exact. Native21 genuinefourprogramsyntax50ac8eaa has Q295 metadata correction542c0017, unchanged nonzero historicalpass1 93bd6af3 and clean currentpass2 c48e845f. SeparateRootsyntaxadoption2fb0a76d explicitly retains that provenance and current closure basis. No compilation rerun or candidate execution follows.

Q296 is source-addressed in separately preserved Source13 producer3, utility9872c7be and clean sourcefb0baf6a. One genuinecompile-only0cbf9e/session95060/final01080c exits0, resultbe9ceee9. Ten observations separate nine active forms from one additional OLD whole baseline context. Complete810379returned closes and15763physical entries qualify this finite happy run. Different actualreview9f9c8aa6 is0D/0S/0N, fully read. SeparateRootgrammaradoption1b2debab supplies no keeper/bootstrap/control/product execution. All26sensitivities/path5/keeper8/45-43-missing2/extra3/directory27/newIO/classifier4-required9-writer5/main11/bootstrap34-48-3/provider/application/final gates remain due.

Permanent87 manifesteace70c6 verifies875files1546940478bytes, including full M4 restoration and Source13 actual grammar through its pending-review boundary. The later Source13 actual review/adoption and F394 reader review require the next supplement. Actualcleanup564f72 exits0, retiring six obsolete M4 incremental generations788files2592062217logical bytes under30exclusive epoch locks. Six current generations and both fresh artifacts remain exact. Incremental allocation5687448to3877316KiB, physical reclamation unmeasured. No Source, artifact, baseline, heldtree, unrelatedDocker or custody deletion.

F359 selectedgrammaraspect2 6c33c906 and F394revision9readeraspect73201b60 have zero new findings within their scopes, not wholeplan approval. F394B1-B4/F298readiness remain blocking, parser APIs/scalar storage unselected. Source-backed F354 reconciliation identifies all eight finite mutant cycles adopted. Earlier publicEndnote/custom/settings positives560cfd9a/9943517f/25378cac remain applicable to unchanged source, while final custom-mark replacement rollback and broader namespace/error rows still need qualification. A test-only existing-frontier proposal is source preparation only.

Policy13 passes256tests with2skipped in114.841seconds. Prose0,26adapters in sync. All111formal states unchanged, nextQ297. Hosted push/dispatch unused. Fullverify, Word, quietF286, hostedCI, three-hostSemVer, F321 and sprintreview/close remain pending.


## F359 property scanner namespace lifetime, Q-S961-INT-297

Independent property-source assessment3c98ae8c reports1defect,0smells,0nitpicks. Root read the complete report. In preserved sourceproposal1, field-PROPOSED.rs.txt:13821 obtains a reader-borrowed ResolveResult from quick-xml0.41.0 read_resolved_event_into. The new use at:14050 extends that mutable-reader borrow across reader.buffer_position at:13826 and later resolver accesses. The actual dependency signature confirms the conflict without a compiler run. This reintroduces the PI6/PI7 lifetime invariant in a distinct changed source, not an observed new compiler exit.

INT registers Q297 under F-X359 and adopts completion of every borrowed namespace use before the next reader access. Carry an owned finite resolved-namespace discriminant or already-computed concrete transition, preserving exact W/W14/W15/unknown distinctions, all211contextual edges and original error order. Do not clone a URI, parse again, relax namespace admission or manufacture runtime credit. Preserve the whole nonzero proposal before a distinct source repair and current independent pass. External-source reconciliation, namespace-generalized captured premises, actual controls, complete P and all formal/final gates remain pending. Formal111states unchanged, nextQ298.


## F359 current primary-source summary counts, Q-S961-INT-298

Independent CURRENT primary-source assessment6cf1f9d0 reports1defect,0smells,0nitpicks. Root read the complete report. The preserved freeze1 RECONCILIATION.md:35 and HANDOVER.md:38 misstate the standard-edge partition as117SDK plus64fresh-schema. Actual distinct contextual evidence is141SDK plus40fresh-schema, totaling181. RECONCILIATION.md:26 and HANDOVER.md:40 also count148corroborating terminal checks as distinct Leaf edges. Those checks cover144distinct standard Leaf edges, with four dual-variant confirmations. All211selected contextual relationships matched, with no missing terminal or semantic table mismatch.

INT registers Q298 under F-X359 and adopts a distinct preserved metadata-only successor stating141SDK/40fresh-schema edges and144distinct Leaf edges covered by148checks. Retain all corroborating rows, exact HTTP response originals and existing source/table bytes. No HTTP rerun, historical-byte recovery, compiler or runtime result follows. A different current review must reach zero before finite source-input qualification. Earlier missing originals and complete P/executable-premise/formal/final gates remain explicit. Formal111states unchanged, nextQ299.


## Native21 B14 diagnostic composition, Q-S961-INT-299

Independent partial-runtime assessmentf0d59c41 reports1defect,0smells,0nitpicks, fully read byRoot. Native21 native_monitor.py:1534 authenticates both complete packets before the UNIT. fd_facts:472 retains the full accumulated close history, which native_fd_contain:397 embeds in the rich hold diagnostic. The real1MiBguard at:245 produces the observed worker-hold-rich-sizeG. NativeControlFault.hold_wait:373-377 accepts only two other diagnostic phases, so the intended bounded UNIT catch at:969 cannot run. Actual B14stderrff257ddf records retained E/R/G and live unknown-owner hold, stdout0 and no final result. Production correctly retains ownership. No kernel close-failure, terminal, resource closure or Green is claimed.

INT registers Q299 under F-X387 and adopts separately preserved bounded descriptor-hold diagnostic facts while retaining the complete actual close/file/descriptor history in its real owner and live holding anchors. Keep full fd_facts for complete result qualification, exact E/R/G acquisition, strict UNKNOWN containment and the1MiB ceiling. Do not clear or truncate history, merely whitelist arbitrary G, retry an ambiguous close or claim process-exit release. The source proposal and different review must prove the bounded diagnostic uses truthful summaries rather than complete-census claims and that UNIT interception remains meaningful. Preserve Native21 and all successful/partial actual records before Native22. The held failed case is never overwritten or replayed. Formal111states unchanged, nextQ300.


## Root bootstrap launch journal, Q-S961-INT-300

Root records a separate first-party orchestration defect under F-X387. Cell796 retained launch responses only in its running isolate and wrote each complete tool transcript after terminal return. Stopping that cell at the real B14 hold left the actual B14 launch API identity/session unpersisted. F387-B14-LIVE-OBSERVATION1.json explicitly records that gap as UNRECOVERED and actual terminal UNOBSERVED. Saved B11-B13 transcripts and their actual returns remain intact. The raw B14handoff and live hold diagnostic do not supply a missing API response. No identity or exit code is fabricated.

INT registers Q300 and adopts an immediate durable launch journal before the first wait, followed by durable exact wait records as each arrives, including nonterminal observations. Add a bounded controller observation stop that returns an explicit unqualified pending case without discarding the child ownership record or advancing to later cases. Persist actual permission/command/API joins and review the changed controller before further adverse execution. Timeout or orchestration stop is not target failure, closure or Green. The historic B14 journal gap remains unrecovered and unqualified. No source/case rerun or result rewrite repairs history. Formal111states unchanged, nextQ301.


## F359 carrier insertion offset, Q-S961-INT-301

Independent carrier-source assessment8718556e reports1defect,0smells,0nitpicks, fully read byRoot. Carrier author1 TEST-ONLY-TRANSFORMATION.json:5 labels character1065392 as an insertion byte offset. The exact supplied16374-byte fragment begins at byte1065396. Inserting it at the recorded byte position does not reproduce the proposed UTF-8 file, although incidental inverse removal still recovers the original because boundary suffixes coincide. Whole source and both actual diffs remain valid.

INT registers Q301 under F-X359 and adopts a separately preserved metadata-only correction to exact byte1065396, optionally retaining1065392 under an explicitly character-based name. Verify exact forward insertion as well as whole inverse/diff correspondence. Keep source58512a22, every13case and prior source/PI7 bytes unchanged. No compiler/runtime credit or historical evidence rewrite follows. A different changed review must reach zero before source disposition. Formal111states unchanged, nextQ302.


## Native21 direct-route scope metadata, Q-S961-INT-302

Normal Native22 source authoring identified an inherited current-scope contradiction in frozen Native21 MATRIX.json:237-238. current_scope claims nine implemented direct UNIT source routes and implemented_direct_UNIT_ids includes the five missing writer drivers, while its own later scope and current source/contract distinguish classifier4, required9 and missingwriter5. Root inspected both the preserved original fields and their proposed successor. All20case objects remain requirements, not executed controls.

INT registers Q302 under F-X387 and adopts coherent current Native22 metadata: four retained classifier source routes, nine required direct IDs, five missing writer drivers and no actual qualification. Preserve all20original cases, the missing production-main11 and the unchanged caller's lack of direct classifier mode. Do not manufacture a runnable caller or executed result from source-fixture availability. Native21 stays immutable history. The author has source-addressed these metadata fields in the separately preserved Native22 proposal, subject to different complete source review and no runtime authority. Formal111states unchanged, nextQ303.


## Root journal parent persistence, Q-S961-INT-303

Independent controller source assessment17cbae34 records1defect,0smells,0nitpicks, fully read by INT. Root proposal2 RUN-ONE-OWNED-CASE2.js.txt:12-13 creates a fresh journal directory and flushes its record and directory, but omits the parent-directory persistence step before launching the child. This does not establish the promised new directory entry persistence boundary. No crash or control execution occurred.

INT registers Q303 under F-X387 and adopts a separately preserved source successor that explicitly opens and fsyncs the containing parent after creating the new journal directory, before recording successful prelaunch permission. Keep actual launch/wait records, immediate emissions, bounded pending ownership and no automatic advance. Preserve the full nonzero source/report and exact forward/inverse evidence, obtain a different source pass and meaningful owned fixtures. Returned fsync calls do not claim power-loss immunity or survival of private temporary-file removal. Historical B14 API identity remains UNRECOVERED, terminal UNOBSERVED and Green false. No formal status, product or final gate changes. NextQ304.


## Root tool-session ownership, Q-S961-INT-304

Independent actual controller fixture assessment01ee2953 records1contractdefect,0smells,0nitpicks, fully read by INT. Proposal3 HANDOVER.md:9 and ROOT-PENDING-RECOVERY-PERMISSION1.json:6/:12 promise the selected independent consumer can recover persisted session21179. Its actual empty wait threw Unknown process id without a response object. Root subsequently recovered the identical saved session from the originating context and obtained actual990385 exit0 with expected finishing output. Both facts remain separate. No universal tool-session rule or failure cause is proved.

INT registers Q304 under F-X387 and adopts the recommended ownership-scoped operational contract. Only the originating Root tool context may attempt resumption from its complete saved API joins under a new finite decision. A different reviewer independently checks those exact records and observed results, without claiming independent cross-context tool resumption. Record the tool-session owner explicitly in future permissions and retain any unavailable or failed resumption as unqualified. Preserve both actual fixture outcomes and nonzero report. No controller algorithm change or fixture rerun is needed solely to correct this contract, subject to a changed independent assessment. This does not repair historical B14, promise future session availability or qualify product/resources/final gates. Formal111states unchanged, nextQ305.


## Residual namespace test resolver API, Q-S961-INT-305

Independent F354 residual source assessment535776ff records1defect,0smells,0nitpicks, fully read by INT. Proposed DESTINATION-TEST1.rs.txt:45 and NATIVE-PROPOSED.rs.txt:108467 call reader.resolve_attribute, unavailable on pinned quick-xml0.41.0 NsReader. The actual API is reader.resolver().resolve_attribute, already used by the unchanged same-file consumer at6244. No compiler was run and no compiler RED is claimed.

INT registers Q305 under F-X354 and adopts that exact one-call correction in a separately preserved test-only successor. Preserve complete nonzero proposal/report and both source directions. Keep all v/o expanded-name, byte-preservation and generic lifecycle assertions unchanged. Obtain a changed independent source assessment before actual application or compilation. Existing seven-body and older finite observations remain exact within their scopes. Whole contract, formal story and final gates remain pending. NextQ306.


## Historical assembly read access time, Q-S961-INT-306

Independent F359 assembly helper source assessmentded93857 records1defect,0smells,0nitpicks, fully read by INT. ASSEMBLE-HISTORICAL-SOURCE.py.txt:75 compares entire os.stat_result before and after reading. Access time belongs to that tuple and a healthy read can update it. The helper has no filesystem precondition excluding that change, so unchanged bytes and identity can be refused. No helper, atime probe or Source export ran.

INT registers Q306 under F-X359 and adopts an explicit exact immutable nine-field handle comparison excluding access time while retaining device/inode/type/mode/owner/group/link count/size and nanosecond mtime/ctime. Keep same-handle/path, hashes, all358inputs/fulltree/threeoverlays/peer checks and original error/close behavior. Preserve complete nonzero helper/report and all directions, then obtain a changed independent source pass before actual assembly. Read-only reviewer Git observations with strict-stderr warnings remain a contextual operational limit, not permission to discard stderr or claim a helper failure. Root must qualify its own launch context. Current product, formal story and final acceptance remain pending. NextQ307.


## Generic lifecycle expected missing specials, Q-S961-INT-307

Independent F354 residual source assessment3ccfb530 records1defect,0smells,0nitpicks, fully read by INT. Proposed NATIVE-PROPOSED.rs.txt:109053 observes every returned note ID/type, but the after-create expectation at109077 appends only the new Normal. This exact generic fixture initially has only positive normal IDs. Both unchanged public creation paths call missing_note_specials, which adds absent id-1 Separator and id0 ContinuationSeparator before the new Normal. No compiler or body ran.

INT registers Q307 under F-X354 and adopts the review's explicit all-type alternative. Preserve the full observer and independently expect the legitimate missing Separator then ContinuationSeparator before the returned normal ID. Keep initial normal-only facts, all ordering/type/properties/producer/owner/reference/held/fresh and reopen assertions, without changing product creation or suppressing special notes. Preserve complete nonzero P3/report and both directions in a separate P4, then obtain a changed independent source assessment before application. Existing clean P2 remains valid narrower source history. Actual residual outcomes, whole contract, formal story and final gates remain pending. NextQ308.


## Historical assembly system Git input role, Q-S961-INT-308

Independent partial-runtime assessment28b6d7ba records1defect,0smells,0nitpicks, fully read by INT. Actual helper2 exits1 at its required read_file(Path(GIT)) call at199 and blanket regular/single-link guard at66. The pinned system /usr/bin/git entry is regular with78links and matching b8763cf2 bytes, as actual Root observation3781da preserves. No helper Git call or Source creation is reached. Failed grant8de57ba0, actual4b3438exit1, raw trace and durable journal remain unchanged.

INT registers Q308 under F-X359 and adopts a finite exact system-Git role bound to a new actual full stable physical row including its real link count, fixed nofollow path, exact content hash, same-handle before/after fields and final path binding. Keep ordinary grant/data/overlay/beforeimage/export files single-link strict. Obtain the full row through one separately authorized actual read, without synthesizing unobserved fields, changing system links or permitting arbitrary multi-link inputs. Preserve the failed attempt and full nonzero source history, then separately repair/review and issue fresh authority. No automatic retry, loaded-image/global-resource claim or product/final acceptance follows. NextQ309.


## Residual application grant byte binding, Q-S961-INT-309

Independent application-helper source assessment7ae8173e records1defect,0smells,0nitpicks, fully read by INT. APPLY-RESIDUAL-METADATA1.py.txt:108 hashes one grant read against Root's argv digest, then109 parses authority from a second read. Later current-path checks do not bind the parsed second buffer to the authorized digest. A transient different authority read restored before recheck is a concrete source counterexample. No such interleaving or changed prior grant is claimed. The pattern is inherited from preserved fcd3.

INT registers Q309 under F-X354 and adopts one retained grant byte buffer, hashed against the exact supplied digest and parsed as authority from that same buffer. Keep secure path/mode/owner/link checks, later current-path rechecks, all permission assertions and exact source/preservation/write boundaries. Preserve whole nonzero helper/report and all directions in a separate successor, then obtain a changed independent source pass before any application. Historical actual healthy observations remain within their exact finite scope, without granting universal race or lifetime immunity. Current actual Source remains4e, P4after843a remains unapplied. Formal and final gates stay pending. NextQ310.


## F357 required recipe custody gap, Q-S961-INT-310

Current F357 source preparation cannot locate the required exact lazy-root-context-readiness1 recipe20bc6ce6 or six-member manifest4f09dda3. The sole plan at .claude/plans/F-X357-design.md:934 and clean historical review at .claude/reviews/F-X357-lazy-root-context-design-pass-1.md:13 bind those originals. The current temporary packet is absent. Root filename and exact full-hash searches over custody Markdown/JSON and restart manifests found no preserved packet. No cause, deleting actor or universal absence outside that searched scope is asserted. Preserved baseline6932702b, canonical amendment and clean historical report remain available, but cannot fabricate the missing original recipe.

INT registers Q310 under F-X357 and adopts a distinctly named replacement source proposal derived from those surviving authenticated inputs. Preserve the exact unavailable-original pins and historical verdict, derive owned before/after hunks and actual tests anew, and obtain a different independent changed-source review before any application/compiler authority. The replacement is never labelled recovered20bc6ce6 or historical4f09dda3. Keep the same narrow two-slot success-only lazy-context direction, exact first-use/error order, old vectors and finite C0-C7 obligations. Any contradiction stops the proposal for contract reconciliation. No old result replay, approval, formal claim or final credit follows. Formal111states remain42completedLOCAL28reviewed17approved15draft2running6pending1blocked. NextQ311.


## F359 deprecated test attribute observers, Q-S961-INT-311

Actual historical lib build3d217d/session36570/final14f483 exited0 but emitted three deprecated quick-xml attribute observer warnings at private field.rs:27107,27231,27597. The three exact test calls use unescape_value. Pinned quick-xml0.41.0 events/attributes.rs:299 delegates that method directly to normalized_value_with(XmlVersion::Implicit1_0,1,resolve_predefined_entity), while normalized_value at84 delegates identically for its supplied version. These are test observers, not a demonstrated product parse failure. The build is not a strict warning gate.

INT registers Q311 under F-X359 and adopts the exact test-only replacement normalized_value(quick_xml::XmlVersion::Implicit1_0) at those three calls. Preserve the successful historical build, all13actual premise/body observations and raw diagnostics before changing Source. Preserve complete before/after and both directions in a private proposal, obtain a different changed-source review, then separately authorize application and affected incremental compile/bodies. Do not suppress warnings, change XML version/entity behavior, alter production or silently rewrite original historical evidence. Current-provider port, wholeP, formal and final gates remain pending. NextQ312.


## F394 private pending bag initializer, Q-S961-INT-312

Independent revision10 reader-contract assessment83d54b13 reports1defect,0smells,0nitpicks, fully read by INT. Sole plan F-X394-design.md:1437/1456/1470/1569 defines TabPositionFacts in lower borders with private entries, explicitly selects no empty/default constructor, but requires sibling CT_Document code to create the separate empty pending bag. A sibling module cannot initialize that private field. This affects first offeredNone and even valid documents with no tabs. No compiler failure is claimed.

INT registers Q312 under F-X394 and adopts a narrow inherent pub(crate) fn empty() -> Self in the existing borders module, returning only the empty Vec. Keep entries private and external populated/default/tuple injection unavailable. Select that exact constructor at the substantive sibling document reader before its existing parse, with successful population and whole-read publication unchanged. Preserve complete nonzero revision10/report before a distinct revision11, reconcile every repeated no-constructor/signature/custody statement, and obtain a different changed contract assessment. Do not add a builder, public population, second read, persistent host or writer cache. B1/B2/B3/B4/F298 and all original acceptance remain blocking. Formal111states unchanged. NextQ313.


## F357 replacement insertion byte coordinate, Q-S961-INT-313

Independent replacement-source assessment8b7efe3d reports1defect,0smells,0nitpicks, fully read by INT. Proposal1 OWNED-HUNKS.json:84 labels final insertion byte_offset_after_prior_hunks646550. After sixteen exact prior transformations that is the character coordinate, while the actual UTF-8 byte coordinate is646568. Using the declared byte coordinate splits the old final marker and does not reconstruct AFTER. Whole forward/inverse patches and old-vector preservation remain exact, with no additional bounded source defect found. No compiler failure is claimed.

INT registers Q313 under F-X357 and adopts a separately preserved metadata-only successor using exact byte646568, optionally retaining646550 explicitly as a character coordinate. Revalidate full byte-forward and byte-inverse against actual complete before/after images, preserve whole nonzero proposal/report, and obtain a different changed assessment. Keep source57b4820d, every old vector, four mechanical adaptations and C0-C7 unchanged. The original Q310 recipe remains unavailable, not recovered. No application/compiler/body/whole-contract/formal/final authority follows. NextQ314.


## F357 changed-review author attribution, Q-S961-INT-314

Root identifies one bounded provenance defect in ended F357 source-pass2 report061f360c at .claude/reviews/F-X357-lazy-context-replacement-source-pass-2.md:9. It says Root authored the original replacement. Actual Root delegation and returned source lease identify native22_grammar_auditor as proposal1 source author, Root as direction/orchestration, native19 as proposal2 metadata author and f354_whole_contract_closure as the different reviewer. The genuine independent reviewer authored neither source nor metadata, so source independence and the unchanged0finding technical assessment are not refuted.

INT registers Q314 under F-X357 and adopts an exact author-role correction by the report writer after preserving the complete ended report and explicit actual author fact. Keep every source/metadata proof and finding count unchanged, identify the correction rather than silently rewriting provenance, and do not run a confirmation review or candidate merely for this factual correction. Preserve old061f360c separately and bind future disposition to the corrected report hash. No Source/application/compiler/runtime/whole-contract/formal/final authority follows. NextQ315.


## Native22 B07 review citation drift, Q-S961-INT-315

Root identifies bounded source-citation errors in ended actual B07 report1868f270. Its meaningful-refusal section cites N/native_monitor.py:1559 for initial key absence and1566 for installing the None fixture. The actual unchanged9817d024 source has the absence assertion at1554 and fixture selection/installation at1562/1563. Actual1559 is B10 drift-helper and1566 selects hold-unit cases. The recorded B07 data and real present-None guard remain correct, so this does not refute the finite technical0finding result.

INT registers Q315 under F-X387 and adopts correction of the report's current code citations by its writer after preserving the complete ended1868report and exact actual source rows. Check every cited Native22/Caller10 line against those current whole files, keep semantic findings/results/scopes unchanged, and add a factual citation-correction note. Do not rerun candidate, give a confirmation review, invent new actual events or silently rewrite original evidence. Bind later Root disposition to the corrected report hash. No B08 or broader authority follows from this repair. NextQ316.


## Module and wrapper hold diagnostic history, Q-S961-INT-316

Source-backed H readiness packet1572dc49 identifies two unexecuted controls blocked by the same diagnostic-size invariant. Native22 native_monitor.py:1493 supplies context.facts(control) to the unresolved-module hold, whose1460 field embeds complete fd_facts history. Wrapper containment at1514 supplies fd_facts directly after another complete Source13 authentication. The rich publisher serializes these facts before its unchanged1MiB guard at245. A real saved unconditional5000-close prefix alone encodes to1448604bytes. This is actual-record scale evidence, not a newly executed H failure. H01/H02 do not allow that extra size G, so strict history validation would leave the real owner hold instead of the intended UNIT result.

INT registers Q316 under F-X387 and adopts a separately preserved successor with direct truthful small module/wrapper hold summaries and complete live ownership/history anchors. Keep full context.facts and fd_facts for complete results, exact first E/all R/G/origins, meaningful declared description faults, strict unknown containment, the1MiB limit and intentional oversize control. Never build the full snapshot then truncate it, clear history, whitelist arbitrary G, retry production ambiguous close or claim process-exit release. Audit every small-diagnostic callback under the reached large-prefix scope, preserve Native22/Caller10/actuals unchanged, obtain independent source review and fresh applicable caller/IO/grammar/authority before affected H execution. Unaffected old observations keep their exact scopes and require explicit applicability before reuse. No H01/H02 launch is authorized. NextQ317.


## F357 current lower test diagnostics, Q-S961-INT-317

The actual first current-lower no-run build emits three compiler warnings in the reviewed private styles5e277718 image. crates/rdocx-oxml/src/styles.rs:8570 retains an unread test Node.local field, :9085 retains unread test Node.attributes, and :8779 constructs a known-invalid UTF-8 literal through from_utf8, triggering invalid_from_utf8. These are actual compiler diagnostics, not a claimed failed body or strict gate result. The complete diagnostic records and source identity are preserved separately while the build continues.

INT registers Q317 under F-X357 and adopts a narrow test-only successor after preserving the complete current epoch. Use the retained local and attribute observations in meaningful independently specified premise assertions where they are required, or remove genuinely unused observer storage without weakening existing assertions. Construct the real UTF-8 error through an explicit runtime test operand while retaining its typed-error refusal assertion. Do not suppress warnings, change product behavior, delete vectors, relax expected output or treat build warnings as accepted strict verification. First retain actual build and selected body outcomes under the unchanged source. Then preserve whole before/after ownership, obtain a different changed-source assessment and run only affected compile/body checks. All M1/M2, current Native/API/B4, whole contract and final gates remain pending. No formal state change. NextQ318.


## F357 C1 root-decoder premise, Q-S961-INT-318

The actual current-lower lazy aggregate fails C1 before its candidate helper call because word_prefixes_at on the constructed bad_root returns Ok, contrary to the required real ordinary decoder error. The assertion at crates/rdocx-oxml/src/styles.rs:9392 reports real ordinary root decoder failure. This is an observed premise failure, not a qualified lazy-cache RED or established production defect.

INT registers Q318 under F-X357 and adopts the bounded recommendation. Preserve the whole actual source and failure. Trace the actual BytesStart construction and ordinary namespace decoder, then supply a genuinely malformed root operand that reaches the same real decoder refusal and still proves success-only slots retry without caching Err. Retain actual precondition assertions, two helper calls and first-error order. Do not inject a synthetic product error, weaken the premise or change production to satisfy a fixture. A separately preserved test-only successor needs whole forward/inverse ownership, independent changed-source review and affected actual compile/body qualification. Original source5e277718, all raw outputs and Nativea4c61fbd remain immutable evidence. Full M1/M2, current Native/API/B4, all165families, whole contract and final gates remain pending. No formal state change. NextQ319.


## F357 C4 defaults-model premise, Q-S961-INT-319

The actual current-lower lazy aggregate fails C4 before its candidate helper call at crates/rdocx-oxml/src/styles.rs:9452. Actual ordinary defaults parsing leaves a required property None where the fixture asserts Some(true). The later aggregate records both C1 and C4 failures and exits101, while the other seven selected test bodies pass. This is an observed ordinary-model premise failure, not successful defaults error equivalence or an established product regression.

INT registers Q319 under F-X357 and adopts the bounded recommendation. Preserve the whole actual source and failure. Trace the literal root prefix URI, captured and closed bytes and real defaults parser. Supply a genuinely supported namespace-qualified metadata partner proving the complete intended model and actual typed-invalid partner, retaining any foreign/rebound form as a separate honest discriminator. Do not relabel a missing model field as a passed premise, drop the case, relax assertions or change production merely to fit the test. A separately preserved test-only successor needs whole forward/inverse ownership, independent changed-source review and affected actual compile/body qualification. Original source5e277718, all raw outputs and Nativea4c61fbd remain immutable evidence. Full M1/M2, current Native/API/B4, all165families, whole contract and final gates remain pending. No formal state change. NextQ320.


## Caller11 populated source-template pins, Q-S961-INT-320

Independent Caller11 source report e1210490 records1defect,0smells,0nitpicks, fully read by INT. ROOT-INITIAL-IO-GRANT.template.json:30 and ROOT-SOURCE-ADOPTION.template.json:5 still select Caller10 literal8cfa while actual Caller11 is46c60269. PRELAUNCH-INPUTS.template.json:20/:23/:25 and bootstrap template:86 retain that old literal row/hash. Prelaunch:13 and syntax template:31 combine current static SHA0f41230f with old139478-byte length and old mtime, while current static has139651bytes. The exact guards correctly refuse these concrete mismatches. No actual IO failure was executed.

INT registers Q320 under F-X387 and adopts a distinct Caller12 source-only successor. Preserve complete nonzero Caller11 and author evidence and actual report. Refresh every populated literal hash and complete current static/literal row after final source construction, check bare rows as well as structured path/row references, retain exact four-field guards and null/false future authorities, and rebuild whole correspondence and seals. Native23 remains unchanged. Root supplies a separate genuine source-pair disposition selecting Caller12. Obtain a different changed-source review before any actor, IO or grammar phase. Do not weaken authentication or reuse old COMMON, IO, syntax or grants. No formal state or product/final acceptance changes. NextQ321.


## F359 scalar recipe typed-owner premises, Q-S961-INT-321

Complete property readiness report dd20b32c identifies a source-backed required-premise blocker in six original recipes, EDGE-001/002/003 in both Empty and StartEnd forms. Their alias/tag/id omit qualified w:val. Actual historical content_control.rs:226 requires that value, with earlier measurement admission at:2540 or typed parse .ok()? at:2568 able to decline the control. text.rs:21598/:21646 installs only Some or retains raw. Therefore these18known/unknown-before/unknown-after schedules cannot prove the planned typed-control/Heading/marker selector premises. No new runtime, top-level error, project refusal or selector result has been observed.

INT registers Q321 under F-X359 and adopts the proposed finite remedy without dropping original coverage. Preserve every original422recipe and all1266original schedules unchanged. Record the actual first reached stage of the18original missing-value schedules under future separate authority, without selector credit. Add18distinct val-enriched partners proving the same contextual edges and both unknown orders after genuine actual typed premises. Do not replace original IDs, fabricate Some or None, exclude other unreduced cases, widen the product parser or call an unobserved fixture admitted. The complete1815schedule/four-aggregate proposal also retains terminal, wrong-parent, event, namespace and owner/order partners. A concrete tests-only source needs independent assessment and separate exact application/compiler/body authority. P1-P10/30atoms, P9 public APIs, geometry39/B1-B3/mutants/current-provider/formal/final remain pending. No source or status authority follows this registration. NextQ322.


## F357 finite Q317 to Q319 remediation accepted

Root fully read independent actual epoch2 report f0391e05,0defects,0smells,0nitpicks. Reviewed test-only styles7d21bc93 applied at218889/session35695/finald0f24f exit0, all270023production bytes and5475peers unchanged. Actual buildb758df/session43978/finalb16f88 has0compiler diagnostics. All four affected bodies pass at1fd382/session85004/final41e29c, including genuine C1raw decoder refusal with two uncached retries, C4complete supported/foreign defaults models and typed-invalid partner, resource34/helper24 and the ninth affected witness. Five unchanged prior finite successes are consumed without invented reruns. Original warnings and failed epoch remain immutable history.

INT accepts finite remediation of Q317,Q318,Q319 only. This closes their observed test/compiler findings, not F-X357 design approval, complete M1/M2/Native/API/B4, all165families, fifteen mutants, strict or final acceptance. No formal feature state or next execution permission changes. NextQ322.


## F359 body launch path, Q-S961-INT-322

Root actual body launch dc5beb exits2 because its command names /private/tmp/s961-f359/property-characterization-run1/ROOT-SELECTORS4.py instead of the existing /private/tmp/s961-f359-property-characterization-run1/ROOT-SELECTORS4.py. BODY4-TOOL-JOURNAL1/LAUNCH.json:4 records that exact wrong request. Python reports that it cannot open the file. The trusted runner and Rust bodies never start, and all planned body output/result paths remain absent. This is an orchestration failure, not compiler, premise, selector or product RED.

INT registers Q322 under F-X359 and adopts correction of only the command path. Preserve complete failed request/response/journal, current reviewed Source64608bd3, successful build/artifact f87536d3 and all four exact discoveries. Derive the corrected request from the actual selected D path, recheck fresh body outputs and Source/artifact guards, and issue a separate one-launch Root retry permission and fresh journal before execution. Do not rebuild, edit source, weaken assertions, overwrite the failed attempt or fabricate body outcomes. No formal state or product/final acceptance changes. NextQ323.


## F359 complete property actual finite disposition

Root fully read independent actual epoch4 report9b810ee1, 0 defects, 0 smells, 0 nitpicks. Reviewed tests-only Field64608bd3/catalog06610d29 and fresh Nativef87536d3 produce four genuine passed bodies at8b3999/session39858/final9e9dda exit0. All1815schedules have actual failed=false observations. Exactly1797reach selector premises and actual results,468Some7 and1329None. The18unchanged missing-value originals preserve actual captured bytes and typed/bookmark counts0 without an index or selector. They receive no selector credit. Distinct enriched partners retain genuine scalar/type/run/marker/event assertions. Original422recipes remain unchanged.

INT accepts that finite historical characterization and the path-only Q322 remediation under separate retry permission. Original dc5beb launcher failure remains preserved and never counts as Rust RED or a passed earlier run. WholeP1-P10/30atoms, geometry39/B1-B3,11mutants, P9API/current-provider, formal and final acceptance remain pending. No formal feature state or new execution authority changes. NextQ323.


## Policy18 restricted launch, Q-S961-INT-323

Root actual policy18 fd268f/session41277/final5c173b exits1 after256tests with7errors and2skips. Durable POLICY18.log:80/:146/:224/:314/:416/:458 reports six PermissionError failures invoking /bin/ps, and:487 reports registry DNS failure. The unchanged suite requires process inspection and the pinned published archive at scripts/test_sprint_workflow.py:6995. This is an unsuitable restricted launch context, not a demonstrated product regression or a passed policy gate.

INT registers Q323 under F-X387 and adopts one rerun of the unchanged complete suite with the required process and read-only network access, saving a new log and actual tool joins. Preserve all original errors, do not skip tests, weaken assertions, change fixtures or replace the archived epoch. Actual later success is required before finite closure. No Source or formal feature state change. NextQ324.


## Qualified policy and current Caller12 IO checkpoint

Policy19 actual7b1438/session31838/finalaae387 exits0 after256tests in98.570seconds with2expected skips. The unchanged suite uses the required process/read-only registry context. INT accepts that finite Q323 launch remediation. Policy18and its7errors remain preserved as the original failed run. Formal111states remain unchanged. NextQ324.

Root fully read independent actual Caller12IOreport271f818b,0defects,0smells,0nitpicks, and separately adopted new Native23file-only admission through c954e7fc. Complete current102/94/4408payloads,16COMMON/4675actual input rows,57startup rows and65787literal-owned returned closes are verified in that finite scope. No monitor execution or old Native22transfer. Separate Native23four-program compile-only qualification1a0f3b/session44720/finald21d64 exits0, receipt43eaccf1, independent actual syntax review pending. Source13cached-two profile applicability, bootstrap cases and all product/final gates remain separate.


## H01 description frontier wording, Q-S961-INT-324

Root H01 permission F387-NATIVE23-H01-PERMISSION1.json:63 labels the selected frontier as actual first E-message conversion. That annotation is imprecise. Independent source report b3c16f8b:49 and Native23 native_monitor.py:1050/:137 distinguish the declared description-message injection before str(E) from actual-message-conversion. The actual H01 trace fires helper-body and description-message only, retaining genuine restoration R, description G and original E/origins. H05 owns the separate actual conversion variant and has not run at this finding. H02 is a declared post-authentication wrapper-body fault with an owned fixture FD, not an observed packet-read failure.

INT registers Q324 under F-X387 and adopts a separate correcting readback disposition. Preserve the original permission, all exact source/program hashes, request/journals/raw output and bounded successful outer returns. Do not rewrite authority, change tests/assertions, rerun unchanged H01/H02 or credit an unexecuted conversion/read failure. Only the exact independently reviewed source and actual declared frontier may be adopted after actual review. This corrects Root metadata, not product behavior or whole acceptance. NextQ325.


## Native23 H01/H02 finite actual disposition

Root fully read independent actual pair reportdf4f019d, 0 defects, 0 smells and 0 nitpicks. Both actual outer controls return0 under the exact fresh Native23 source and grant. H01 reaches the declared pre-str description-message G with genuine helper E and restoration R retained. H02 reaches the declared post-authentication wrapper-body fault with a held fixture reader, then separately verifies its single close and immediate EBADF. Both failed targets remain fatal after independent known-fixture cleanup. Diagnostics are4174and3130bytes under the unchanged1MiB guard, with full histories retained outside those callbacks. H02 actual stdout1060bytes supersedes the preserved erroneous handover shorthand1033.

INT accepts finite Q316 callback remediation and Q324 Root readback correction only. Original source, tests, authority annotations, raw results and journals remain unchanged. Exact actual conversion belongs to H05, separately observed but outside this pair adoption. No real packet-read failure or unknown-owner/global release is inferred. Other Native23cases, Source13core/keeper, full product/provider/formal/final gates remain pending. Policy20passed256tests with2expected skips. NextQ325, formal111states unchanged.


## Native compacted model and omission lifetime, Q-S961-INT-325

Independent F357 source pass1, SHA3fc41f76, records D1 at proposed Native document.rs:32608/:32627. Assignment evaluates the new read before dropping the old conservative parsed Arc, so both models overlap although the old one has no remaining use. The omission Vec also survives its last compaction through later read/proof/equality work. The retained plan:248/:437 requires retiring those obsolete owners before distinct model growth. No measured RSS/OOM or executed test failure is claimed.

INT registers Q325 under F-X357 and adopts release at actual last use before the new read. Preserve no-deletion reuse, mandatory old error order, actual read/proof counts, atomic publication and legitimate reference-plus-append equality coexistence. Add a discriminator observing the real production lifetime boundary, not a flag merely claiming release or a new allocator framework. Preserve the complete nonzero proposal/report and derive a distinct source-only successor before independent changed-source review. Original Source357 remains unchanged. No application, compiler or runtime authority.

## Public plan documentation visibility, Q-S961-INT-326

The same independent F357 report records D2 at proposed styles.rs:299/:451. Inserting private owner declarations after the existing doc-hidden attribute attaches it to private StylesPlanPhase instead of public StylesPublicationPlan. The public plan is unintentionally exposed in generated documentation although the selected contract preserves that boundary. No rustdoc execution or new callable method is claimed.

INT registers Q326 under F-X357 and adopts restoring the existing attribute immediately on its original public plan. Preserve the private declarations, public signatures, existing helpers/tests and all unchanged bytes outside both narrow repairs plus the meaningful lifetime discriminator. This is no selected documentation-surface expansion. Preserve original source/report before a separate clean source assessment. Formal111states unchanged. NextQ327.


## Legacy combo public-value QName oracle, Q-S961-INT-327

Independent F359 runtime pass1, SHA560dd9e0, records D1 at historical Field:27638/:27664/:27692 and lower content_control.rs:383/:401/:409/:466. All38 initial selections pass, but L7 later requires its original W15 ComboBox root after a real value publisher that already normalizes non-Word ComboBox metadata. The actual value count and live/reopened kind, text, id and alias checks succeed before that root observer fails. Exact post-edit XML/QName and inner children were not emitted. This is a new compatibility-oracle contract defect, not a demonstrated product regression. The six-child batch remains nonzero with codes0,0,101,0,0,0.

INT registers Q327 under F-X359 and adopts the independent recommendation. Preserve the complete failed proposal, application, build, artifact, source, assertion and raw run. Derive a separately reviewed diagnostic-only source successor that captures actual before/after/reopened XML, resolved type QName, parent and exact children before the unchanged assertion. Do not infer saved bytes, remove L7, weaken its expectation, convert it to None or count its initial selection as value completion. Only after actual diagnostic evidence may a separately reviewed resolved contract be selected. No original Source mutation, compiler or runtime authority follows from this direction. Formal111states unchanged. NextQ328.


## Custody prior-checkpoint reference rewrite, Q-S961-INT-328

Root checkpoint105 local copy attempt f0d587/session86471/final86ee68 exited1 during its initial census at CP105-LOCAL-COPY1.py:17/:31. A broad checkpoint-name substitution also rewrote two selected prior104 HOME receipt/log inputs into nonexistent105 names. The payload directory and manifest were not created, and no original was changed or deleted. Preserve the failed script, permission, actual log and terminal identity.

INT registers Q328 under S96.1 custody and adopts replacing only those two selected input names with the existing verified104 records in a distinct refined utility. Keep105 output names and permanent104 ancestry. Check the exact correction and original nonmutation, then rerun the finite local copy. Later HOME copying must use explicit selected names and preserve the failed local evidence. Formal111states unchanged. NextQ329.


## Custody HOME destination reuse guard, Q-S961-INT-329

Root checkpoint105 HOME attempt9f726c/session9475/final18adf8 exited1 at its existing-destination guard. The reused template retained destination104 although its inputs and outputs were105. The guard prevented all destination creation and writes. Permanent104 remains untouched. Preserve the failed utility, permission, log and actual terminal.

INT registers Q329 under S96.1 custody and adopts an explicit fresh105destination in a distinct utility with exact basename, parent and prior104existence assertions. Select failed/refined evidence explicitly and require105absence before copying. Never overwrite or delete an existing custody checkpoint. The105local payload remains verified and unchanged. Required policy is queued after the active single Cargo compiler lease. Formal111states unchanged. NextQ330.


## Lower dependency redundant block warning, Q-S961-INT-330

Actual F357 M1 build3 launch51205f/session11689/finale88384 exits0 and compiles both selected libraries, but its JSONL contains one unused_braces warning at historical styles.rs:1332. The enclosing block around the cfg(test) finite-observer statement and actual namespace lookup becomes redundant in the normal dependency context. No test result or strict diagnostic gate is claimed from compilation.

INT registers Q330 under F-X357 and adopts a narrow syntax correction preserving the actual test observer, lookup, all inputs, production behavior and old assertions. The compiler's shortened suggestion must not delete the observer. Preserve complete source2, actual build3, artifact and subsequent selected-body evidence before a distinct source successor and independent changed-source assessment. Current compiled artifact may receive separately granted finite characterization, with this warning disclosed. Formal111states unchanged. NextQ331.


## Diagnostic application catalog schema, Q-S961-INT-331

Root F359 diagnostic application992337 exited1 before opening or changing Field. Its reused F357 catalog reader at ROOT-APPLY1.py:28 expected nested files/directories tables, while the existing F359 current catalog has flat file rows and a separate146-directory catalog. The complete-catalog equality guard stopped the schema mismatch. Source, old artifact, assertion and raw failed batch remain unchanged.

INT registers Q331 under S96.1 integration tooling and adopts the already used F359 flat-catalog application flow in a fresh authority directory. Preserve failed utility, permission, raw stderr and actual journal. Require the exact current5040file and146directory rows, full membership, reviewed before/after hashes, three-hunk byte proof and verified106local custody. Do not translate away metadata or weaken the guard. This is a finite trusted application, without reusable adverse-helper qualification. Formal111states unchanged. NextQ332.


## Native save test publication owner, Q-S961-INT-332

Independent F357 runtime reportbca602b4 records D1 at historical Native:63952/:63960/:63963 and the actual save lifecycle:31148/:31165/:31175. The new normal-route test discards to_bytes returned ZIP, then asserts against the receiver package. Save preparation uses a staged clone and only installs it into the receiver for field normalization. Its actual changed-style work runs, while the observed receiver package remains original. This does not establish incorrect returned output. Sixofseven bodies pass. All planned completion/lifetime/cache assertions after the first failed literal comparison remain unreached.

INT registers Q332 under F-X357 and adopts resolving the observer contract against the actual publication owner. Preserve New and every literal whole-part expectation, original source/assertion/raw failure and all successful finite results. Retain actual public saved output separately from cache assertions on an actual prepared publisher owner. Do not infer the discarded ZIP, replace New with Base, skip any normal/template/full/append/compaction tuple or invent a zero lifetime result. Source-back the correct-owner cache/repeat and immutability obligations before a combined successor with the narrow Q330 warning repair. Independent changed contract/source assessment must precede application/runtime. Formal111states unchanged. NextQ333.


## Bounded characterization checkpoint after Q332

All34current Native23 named controls have genuine expected outer results and independently clean actual reviews,0defects,0smells,0nitpicks. Root fully read and finitely adopted the13H/P controls and21B controls. Expected failed targets and three FAILED inner paths remain failed. Source13core/keeper/main/application, OS/ABI/C2, whole resource/provider/product and final acceptance are still unqualified.

F357 source2 compiles both libraries with Q330 warning disclosed. Four lower and two Native bodies pass. Its first Native route fails the receiver-package observer and does not qualify any later completion/lifetime/cache vector. Q332 correct-owner contract authoring is pending, with no altered expected New XML. F359 epoch5 has38passed initial selections but a nonzero imported value aggregate. Q327 diagnostic source has clean independent assessment, unchanged original assertions and a separately applied904f6a2a afterimage. The first prewrite schema failure Q331 is preserved, and exact-schema application2 returned0. Diagnostic build6 is in progress at this checkpoint. No resolved QName oracle is selected.

The bounded F394 removal-prefix contract is independently clean and its one insertion is adopted in sole draft plan47a3c0bb. Twelve cases are unexecuted and both after-only error partners remain unresolved. B1/B2/B3/B4/F298LOCAL and every original acceptance row remain. Tests-only source authoring is separate from approval or claim. GitHub refresh14 at2026-11-20T02:35:55.327283Z finds12true open issues,6open PRs and237all-state PRs, with all four inventories byte-identical to13. Existing87acceptance mappings remain.

Permanent105and106custody copies are verified. One obsolete F359 incremental generation and lock removed1372485248logical bytes, retaining the current generation and saved binaries. No physical reclaim is attributed. Policy25passes256tests with2expected skips. Formal111states remain42LOCAL,28reviewed,17approved,15draft,2running,6pending,1blocked. All drafts/provider barriers and final gates remain. No push, dispatch, main merge, tag or release. NextQ333 and nextGitHubF395unused.


## Native append fixture admission, Q-S961-INT-333

Independent F357 actual runtime pass2, SHA8f24350b, records D1 at historical document.rs:63920 and the unchanged append classifier:3093. The fixed SOURCE omits xmlns:r, while the real scanner requires both Word and relationships root bindings. Actual first append-labelled normal window selects full fallback, work[1,1,1,0,1,0], and fails branch assertion:63971. The first two full primary/companion/repeat sets complete six windows. Later append and all template windows remain unvisited. Adding a binding alone is not yet proven sufficient for every classifier predicate.

INT registers Q333 under S96.1 F-X357 and adopts separate explicit fixture-contract resolution. Preserve original missing-binding source and nonzero as a real fallback control. Derive namespace-complete append-positive operands from all actual source/model/count/lexical/fit requirements, retain eight primary branch/lifetime obligations and four companions plus eight repeats, and preserve a paired missing-binding negative. Amend literal expectations explicitly through independent contract and source assessment. Do not weaken append expectations to full fallback or change product admission for the fixture. Current source3 and every raw observation are preserved in checkpoint109. Formal111states unchanged. NextQ334.


## Checkpoint prior-reference substitution, Q-S961-INT-334

Root checkpoint109 initial pre-census utility failed at CP109-LOCAL-COPY1-FAILED-PRE-CENSUS.py:17/:31 because a broad checkpoint substitution changed the selected prior CP108-HOME-EXECUTION1.json reference to nonexistent current CP109-HOME-EXECUTION1.json. Actual0f6206/session34903/final81db60 exits1 before payload creation. No evidence or Source was deleted or rewritten.

INT registers Q334 under S96.1 integration tooling and adopts exact reference correction with the failed utility and log retained. Corrected741272/session70670/finalbe8fff exits0 and verifies all16958files,1467024788bytes and109selected roots with complete source rehash, distinct exact copies and membership. Manifestf72ad0a0. Permanent109 copy is separately in progress, no completion inferred. Future checkpoint derivation must validate every selected prior reference before launch and retain existing-destination guards. Formal111states unchanged. NextQ335.


## Removal characterization boxed XML operands, Q-S961-INT-335

Actual F394 first no-run build b0e775/session62040/final317489 exits101 with seven compiler errors and no test artifact or body. Five new fixture constructions at historical document.rs:59481/:59495/:59509/:59511/:59600 pass Vec to existing BodyContent::RawXml(Box<Vec<u8>>), defined in lower document.rs:10172. The retained-raw assertion:59525 compares Box<Vec> with Vec. These are test-source type mismatches, not product behavior failures.

INT registers Q335 under S96.1 F-X394 and adopts boxing only the fixture operands and comparing the actual retained payload bytes through the existing concrete representation. Preserve original failed source, complete diagnostics and all12cases/event oracles. Do not change product enum/type or delete any actual retained-byte assertion. A distinct seven-site successor with full ownership proofs and independent changed-source review precedes application and new compile. No body, formal approval or final credit. NextQ336.


## Removal glossary immutability operand, Q-S961-INT-336

The same actual F394 build reports E0369 at historical document.rs:59302. The test compares Option<Arc<CT_GlossaryDocument>> using assert_eq, but the existing lower glossary.rs:118 type does not implement PartialEq. No glossary mutation or successful immutability oracle was observed because compilation failed.

INT registers Q336 under S96.1 F-X394 and adopts a test-only concrete immutability oracle that retains actual owner identity and complete supported glossary/model content checks. Do not derive product equality, add an abstraction or weaken this to presence-only. Preserve before source and all failed compiler records. Independently assess the proposed exact oracle and all unchanged case/producer/retained-state obligations before actual compilation and body qualification. Formal111states unchanged. NextQ337.


## F359 finite legacy QName remediation adopted

Root fully read ended independent runtime348f2254,0defects,0smells,0nitpicks. Actual source7 build6084d9/session2125/finald9ae63 exits0 with zero compiler messages. Exact discoverydfa805/90078/final081bd2 precedes bodyb19ce7 exit0. All8imported legs,197event operands and8value/refusal completions pass. Actual beforeW15, published/reopenedWord and exact47childbytes remain independently checked, with complete post/reopened XML equality.

INT accepts finite Q327 remediation only. Prior failed epochs remain unchanged. Whole P9/P1-P10/current-provider ancestry, all remaining mutants/HLD/scoped/formal/integration and final union debt remain. F-X359 stays draft and formal111states are unchanged. F357Q333 and F394Q335/Q336 remain open test-contract/source repairs. Latest affected policy27 passes256tests2skip in69.779s. Permanent109a90f482d preserves16967files1487006620bytes, with complete originals rehashed and no originals deleted. Only obsolete F357 incremental generation and completed GitHub15 temporary metadata were removed after artifact or durable-copy checks. No push or dispatch used.


## Saved removal whole-part fixture mismatch, Q-S961-INT-337

Actual F394 source2 bodydff46d exits wrapper1/child101 at historical document.rs:59494. O0/P0 and S0 operation/prefix assertions return, then the complete saved-main XML differs from S0_EXPECTED. Raw stderr:88-89 preserves both full byte arrays. Actual bytes include the existing writer declaration/root bindings and started sectPr, while the fixed expected literal has a shorter root and empty sectPr. No later W0/A0/I0/I1/U0/T0/T1/G0/G1 observation is reached. The separate build2 exits0 with zero compiler diagnostics. This is an observed whole-part oracle mismatch, not yet a product causal verdict.

INT registers Q337 under S96.1 F-X394 and adopts preserving the complete source2/application/build/artifact/raw failure before resolution. Independent actual review must trace the real producer/publication stage and sole contract. Resolve any necessary fixed-literal amendment explicitly from the existing supported writer/source contract, retaining original input and failure, full independent expected bytes, all retained opaque/property/marker/package assertions and twelve-case denominator. Do not copy actual output into an oracle, drop the comparison, declare a passed run or change product serialization merely to satisfy a fixture. Any separately selected contract/source repair needs independent assessment and affected actual body qualification. Formal111states unchanged. NextQ338.


## Continued bounded qualification checkpoint

F357 append-fixture contractd1f3f2df has0defects,0smells,0nitpicks. Its exact13630byteappend is selected in the sole draftplan15d441c7, with positive8/4/8 and separate negative4/2/4 and all actual admission premises retained. Source4 authoring is separate and unexecuted. Q333 remains open.

F394 source2 independently passes changed-source assessment5c479c68. Actual662b4c applies only nine test hunks with5512peers/146directories unchanged. Build2d8bcb/session75770/finalf44990 has zero compiler diagnostics. Finite compiler remediation of Q335/Q336 is accepted from independent actualc09238dc, but the bodydff46d is nonzero on Q337S0. Later nine cases and Some-glossary runtime oracles remain unvisited. Separate fixed publication-stage literal contract resolution is selected before any source3 repair.

F387 actual direct4 independently passes5307ef2b and receives finite Root adoption for four synthetic framing observations only. Real terminal0bbe94, exact240byte stdout, empty stderr and complete actor/source guards match. Required9/missingwriter5/original20/main11/actualNative/helper/resources/providers/product/final debt remains. Writer5 readiness identifies missing exact consumer seams and held-target custody rather than supplying a driver. F359 P9 public TOC consumer contract preparation is distinct from its accepted finite imported/value/property evidence.

Policy28 passes256tests2skip in91.776s. Permanent111manifest630183be preserves16134files977145159bytes with complete original/copy checks and no original deletion. GitHub16 at2026-11-20T04:17:37.670454Z has no changed rows against15, preserving87existing mappings. Only idle obsolete cache and completed archived GitHub metadata were removed. Six rdocx-filtered Docker queries return zero matches. Formal111states, all final gates and unused hosted push/dispatch remain unchanged.


## Publication-frame component accounting, Q-S961-INT-338

Independent F394 oracle-contract pass1, SHA9f88230e, records D1 at proposal1 PLAN-INSERTION.md:106-108, REPORT.md:21 and LITERAL-STAGE-GEOMETRY.json:10-20/:32-42. Both complete fixed S0/U0 literals and their hashes are correct. Their exact296-byte frame increase is55declaration plus231root plus10section bytes. The prose instead states233root plus8section. Geometry correctly subtracts379-148 and314-83 but pairs231with8 and incorrectly claims exact296component correspondence, although those recorded components sum294.

INT registers Q338 under S96.1 F-X394 and adopts a metadata-only successor. Preserve complete nonzero proposal/author/report. Correct every component statement, both section-delta rows and explicit component-sum checks while keeping all six literal bytes/hashes, inputs, source references, actual history and normative behavior unchanged. Regenerate only the affected append/afterimage/diffs/correspondence/seals before a different changed-contract assessment. Do not invoke a candidate or product writer, alter an expected XML literal, change serialization or infer U0 success from this arithmetic. No source3 or canonical plan adoption yet. Formal111states unchanged. NextQ339.


## Custody checkpoint ancestry label, Q-S961-INT-339

Root found stale descriptive ancestry at CP111-HOME-COPY1.py:57. The verified checkpoint111 manifest describes checkpoint108 and prior107, although its destination and complete authenticated payload are checkpoint111, extending permanent110. Actual712cb9/session58121/finalf215ff exits0. Manifest630183be and all16134 copied files remain unchanged.

INT registers Q339 under S96.1 F-X394 custody metadata and adopts an explicit corrective sidecar, preserving the original script and sealed evidence. The sidecar binds the original manifest and actual execution, identifies checkpoint111 and prior110, and supplies no new runtime or product acceptance. Checkpoint112 must use explicit112/prior111 semantic labels and preserve both original and correction. Formal111states unchanged. NextQ340.


## Warm-target issuer preflight, Q-S961-INT-340

Actual F394 source3 build launcher5d5b15 exits1 before Cargo at ROOT-BUILD3.py:27 because the Root permission omitted warm_same_source_target_authorized. The current dedicated target belongs to the same unchanged private source tree, with only the independently reviewed two test literals applied. No CARGO3 output or compiler result exists. This is a Root issuer preflight failure, not a candidate compiler failure.

INT registers Q340 under S96.1 F-X394 and adopts preserving the original permission/helper/journal/raw failure, then issuing a distinct bounded successor with the explicit same-source warm-target field and unchanged source/target identities. Preserve all guards and actual pending obligations. No test outcome follows. Formal111states unchanged. NextQ341.


## Comment source-marker fixture frontier, Q-S961-INT-341

Actual F394 Source3 Native dfe633a7 compiles without diagnostics after bounded issuer-preflight repair. Fresh exact discovery389ded/session34600/finala03fa0 precedes body5bf627, wrapper1 and child101. The marker helper at current document.rs:59365 observes an empty source inventory against expected [(0,0),(0,1),(0,2)]. This is the T1 setup marker assertion before its removal operation. Prior S0/U0 literal comparisons and preceding source-ordered checks return, while T1 operation and later glossary cases remain unvisited. No complete twelve-case aggregate exists.

INT registers Q341 under S96.1 F-X394 and adopts preserving Source3, application, compiler/artifact and complete raw failure before independent causal review. Trace the actual comment authoring, typed model and saved-source publication contract. Resolve the fixture premise explicitly without deleting marker assertions, substituting fabricated inventory, suppressing real work or changing product behavior to satisfy the fixture. Any contract/source repair needs separate assessment and actual affected checks. Formal111states unchanged. NextQ342.


## Finite publication fixture remediation accepted

Root consumed independent F357 actual reviewbe8014cb,0defects,0smells,0nitpicks. Actual Source4 Native build5 has zero diagnostics. Fresh exact discovery precedes body47646e/session78987/final83b127 exit0. All4positive and4negative fresh twins, positive8/4/8 and separate fallback4/2/4 windows pass. INT accepts finite Q333 remediation only. Whole M1/M2/full165, allocator/error/provider/scoped/formal and final gates remain due.

Root consumed independent F394 actual review4b9202b0,1defect Q341,0smells,0nitpicks. Nine source-ordered rows O0/P0/S0/W0/A0/I0/I1/U0/T0 return. Both adopted S0/U0 full-publication literals and following preservation checks pass, so INT accepts finite Q337 remediation only. The body remains child101 at T1 setup. T1 removal/refusal/rollback and G0/G1 remain unvisited. A separate fixture publication contract is being prepared. Both original failures remain unchanged history. Formal111states and all final gates remain pending.


## P9 paragraph borrow type, Q-S961-INT-342

Actual current-provider F359 build1 compiler diagnostics report E0308 at Field:26578. The saved-output test helper first infers Vec<&Box<CT_P>> from a direct body paragraph, then pushes a nested control paragraph of type &CT_P. The same authored helper is duplicated in the normal regression addition. The compiler error is preserved in CARGO1-STDOUT.jsonl. No P9 body outcome exists, and the remaining compile job is still pending.

INT registers Q342 under S96.1 F-X359 and adopts a test-only explicit concrete borrowed-paragraph vector type in both copies. Preserve the full Source1/application/compiler failure before preparing exact owned hunks. Keep all inputs, operation sequences, observers, saved-byte and marker assertions, current provider hunks, production and every other source byte unchanged. Independent changed-source assessment and actual affected compilation/discovery/body qualification remain mandatory. No product change or full P9 credit follows. Formal111states unchanged. NextQ343.


## Current P9 visit diagnostic, Q-S961-INT-343

Actual F359 Source2 build2 succeeds with one dead_code warning at current Field:13464. TocFragmentIndex.visits is collected by the owned historical port but no current selected consumer reads it. This is one compiler warning, separate from the repaired E0308 and from any P9 runtime outcome.

INT registers Q343 under S96.1 F-X359. Adopt a meaningful test-only diagnostic read of the actual constructed index visits in the current P9 observation path, without suppressing the warning, fabricating a budget bound, changing production or claiming B3 qualification. Preserve all existing assertions and counters. Inspect current actual P9 body outcomes first, then batch any affected source remediation and independent assessment before the next compile. Formal111states unchanged.

## Pilot public-boundary observation, Q-S961-INT-344

Independent F357 M2 Source1 review767a10fc reports D1 at proposed Native:30941/30947/31211 and regression:425266/425275/425276. Required snapshot rows30/31 instrument Document::save, while the actual pilot calls to_bytes. Healthy and failed schedules cannot reach those required observations. No candidate was executed.

INT registers Q344 under S96.1 F-X357. Move the scoped observations to the actual existing to_bytes staging boundary and captured Result, preserving its single call, original error/commit order and receiver identity assertions. Reconcile the unrelated save instrumentation. Do not call another save or weaken required rows. Preserve Source1 and the nonzero review before a separate exact Source2 proposal and independent assessment.

## Pilot role-specific causal order, Q-S961-INT-345

The same independent review D2 cites proposed regression:425285/425306-425308 and Native:32657/32675/32691. The proof-only pending event is incorrectly required to precede the first kind20, which is the earlier authored-main result. The real valid pipeline completes main before entering conservative proof, so that assertion is impossible for the selected proof-only schedule.

INT registers Q345 under S96.1 F-X357. Match the pending cause to its own actual selected-role completion or proof-return event, retaining real global main-before-proof order and existing main-refusal/old-writer-error dominance. Do not delete the causal check, relabel main as proof, move product work or invent a result. Separate source review and actual four-schedule qualification remain required. Both findings are unexecuted instrumentation/test defects. Formal111states unchanged. NextQ346.


## Source4 characterization baseline accepted

Independent fresh actual review9895c76f has0defects,0smells,0nitpicks. Source4 compiler4 has zero diagnostics, fresh exact discovery precedes bodya546b8/session72507/finalf4a7b8exit0. All12 fixed characterization paths return, including actual T1 saved-source premise/refusal/24event rollback and G0/G1 independent owner/Some-glossary retention assertions. INT accepts finite Q341 remediation and this exact twelve-case baseline only. Both real compiling sensitivities/restoration, after-only partners, full F394/formal and final gates remain pending.

## Sensitivity ledger arithmetic, Q-S961-INT-346

Independent contract review147d32ce D1 cites CONTRACT.md:41/:66 and the actual ONE_OWNER30-event array. The selected duplicate adds exactly three events, giving33, while the selected bypass removes two, leaving28. The contract instead predicts34/29.

INT registers Q346 under S96.1 F-X394 and adopts a metadata-only successor correcting every predicted total to D33/B28, retaining the actual30/40 baseline limits, hooks, source mutations, all input bytes and every original assertion. Preserve the nonzero contract/review and independently reassess the exact corrected contract before source preparation.

## Sensitivity assertion location, Q-S961-INT-347

The same review D2 cites pinned locations which instead identify W0 setup and later helper assertions. In current Nativeebcf0d03, S0 prefix is59493 and whole semantic checks59494/59495. The intended direct comparison is59247, and owner-slot comparison59252through59256. The proposed three-line common checkpoint shifts later S0 locations, not these earlier helper locations.

INT registers Q347 under S96.1 F-X394 and adopts correcting all baseline and derived checkpoint citations with exact source anchors and assertion labels. Change no fixture, expected value, mutation or actual history. A raw line number cannot replace the intended semantic checkpoint or kill ledger. Formal111states unchanged. NextQ348.


## Bounded review dispositions after publication baseline

INT accepts Source2 P9 runtime review629c964a within its three library and five normal regression bodies only. Actual affected compiler0 and all8 bodies pass, resolving finite Q342. Q343 remains open until the independently reviewed diagnostic-only Source3 is compiled and its three affected library bodies pass. Normal REG2 five-body evidence remains applicable through exact cfg(test) elision, not a fresh execution.

F357 Source2 independent reviewd967c97c has0defects,0smells,0nitpicks for Q344/Q345 source repairs only. Its four actual allocator schedules, linking and native thread/backend premises remain pending. No actual M2 Source or compiler result exists.

F394 sensitivity contract2 reviewd9fcea19 has0defects,0smells,0nitpicks and supports finite Q346/Q347 metadata remediation only. Real duplicate and bypass mutations, semantic-before-work checkpoint green, intended kills, byte inverses and fresh restored baseline remain required. No actual sensitivity ran.

F353 producing-relation review56f37115 has0defects,0smells,0nitpicks. INT adopts only the4514-byte documentary append, sole draft3a3f609a. Callable cross-crate interfaces, exclusive partition, stable transaction/error order, endnote/later-import and F362 provider closure remain open. No type/API, getter, debit or Source grant follows. Formal111states unchanged. NextQ348.


## Cleanup launch provenance, Q-S961-INT-348

The cleanup worker reported launch/session identifiers without surfacing or storing the API response. Its correction at .claude/scratch/S96.1-restart-20261116-1/RESTART-CACHE-CLEANUP-ORCHESTRATION13.json:6 withdraws those identifiers and records the original terminal as unobserved. No unauthenticated handle was polled and no completion is inferred.

INT registers Q348 under S96.1 F-X394 custody and adopts preserving the correction, prohibiting a second cleanup launch, identifying the actual live producer from fresh process/log evidence, and requiring exact filesystem and preserved-artifact readback before resource release. Future launches retain the actual API response before reporting identifiers. The existing bounded Root controller provides that capture for subsequent jobs. Cleanup completion and its independent actual readback remain pending. Formal111states unchanged. NextQ349.


## Restart cleanup and finite custody disposition

The user explicitly approved the narrow canonical-cache exception. Cleanup removed827144 exact rebuildable regular paths and51 empty incremental directories. Fresh readback215b9e/session88529/final6f5fd8exit0 proves every selected path absent, all506 preserved artifacts physically and byte-exact, no open cleanup log and no live known producer. Disk reports881498520KiB available after the operation. The observed global free-space increase is253751574528bytes, without exclusive attribution. Held and unfinished worktrees, all custody and unrelated Docker remain unchanged.

INT accepts finite Q348 correction and actual filesystem/resource outcome using separate fresh readback. The original cleanup CLI terminal remains explicitly unobserved, and its withdrawn identifiers supply no authority. The Root actual-response journal protocol is used for subsequent jobs. No native/product/final gate follows. Docker reports34338988032bytes memory with all six rdocx name/project resource queries empty.

Permanent116 content passed complete post-restart readback17612files/709directories, with only the explicit historical device-number change. F359 Source3 recovered into a fresh tree5528files/146directories, Field54311640 and all5527peers exact. F394 common checkpoint independentd4ad01ab has0defects,0smells,0nitpicks and recovered into a separate fresh tree5513files/146directories, Nativef004263f and all5512peers/comments exact. Their actual new-generation compiler/body qualification remains pending. Formal111states unchanged. NextQ349.


## Borrowed related-source callable citation, Q-S961-INT-349

Independent F353 API contract review507f554e reports0defects,0smells and1nitpick. N1 cites proposed REPORT.md:24/:62, which locates borrowed TemplateMainSources::related_source at Native11186. That line is the distinct mutating TemplateMainWriter::take_related_source. The borrowed lookup is11161through11168.

INT registers Q349 under S96.1 F-X353 and adopts correcting only those documentary callable/pairing citations, labeling the &self borrowed Option result separately from the &mut self fallible take/fallback result. Preserve the prospective API, producer-authority rule, fallback behavior, positive/Unknown boundaries, unchanged5640-byte appendix and all private construction/error/transaction/provider gates. Preserve the nonzero report and original packets. A separate metadata successor and independent pass2 precede adoption. No source or execution change is authorized. Formal111states unchanged. NextQ350.


## Finite TOC diagnostic and API citation dispositions

Independent restarted F359 actual review18ede0b8 has0defects,0smells,0nitpicks. Fresh Source3 compilation329698exit0 has zero diagnostics, and actual body95f853exit0 passes all three affected library cases. Six actual identity-guarded index observations are present. The block path correctly receives no invented index visit. All original reports, literals,0/0/0 and1/0/0 allocations and saved outputs pass. INT accepts finite Q343 remediation only. Prior five normal regression bodies retain their separate producer/applicability, with no new execution. Whole provider, B1/B3, geometry39, mutants, formal and final gates remain pending.

Independent F353 API contract pass2dbec951d has0defects,0smells,0nitpicks. INT accepts finite Q349 citation repair and the bounded prospective single-method recommendation, adopting the unchanged5640-byte append into sole draft716be499. The method is real additive Rust surface if implemented, including doc-hidden exposure. No production API or source changes occur here. Actual private producer/forwarder construction, fallible metadata/error priority, stable transaction, exclusive recipe and F333/F362 readiness remain open. Formal111states unchanged. NextQ350.


## Common semantic checkpoint actual baseline

Independent fresh carrier runtime review4e664de7 has0defects,0smells,0nitpicks. Actual compiler15a60eexit0 has zero diagnostics, exact discoveryd35233exit0 precedes aggregate bodya03b4e immediateexit0. The fixed uncaught loops and returned assertions establish all twelve internal paths, without inventing twelve raw prefix frames or separate children. Actual S0 semantic completion is rawline85, with full expected main and unrelated-part checks before original work assertions. Actual T1 ZIP and partial refusal/rollback, plus both independent glossary-owner assertions, remain intact.

INT accepts this finite common-carrier baseline only. D33/B28 genuine mutations, separate source reviews, intended work kills after the semantic checkpoint, byte inverses and actual fresh restored12green remain pending. Both after-only error partners, full F394/provider/formal and final gates remain open. The sole plan stays draft. NextQ350.


## Coupled allocator pilot actual result

Independent F357 runtime review6a786146 has0defects,0smells,0nitpicks. Actual integration-only compiler a4be67exit0 has zero diagnostics, discovery6ecb6eexit0 precedes bodyf74753 immediateexit0. The single uncaught pilot returns through four fixed schedules with35/34/32/13 real trace events and gap=false. Three actual fault arms refuse the selected224-byte/alignment8 allocator request before System allocation, observe real try_reserve Err and actual pending Allocation. The proof-only public save succeeds, the main-only arm returns OutOfMemory after original mandatory stages, and the later real border InvalidValue dominates in the combined arm. Original receiver/source/cache identities and fixed359-byte successful output assertions pass.

INT accepts only this instrumented host/profile pilot and finite Q344/Q345 remediation. Four normal-return restorations pass. No unwind, overlap/concurrency, installed ABI or universal OOM theorem is inferred. Full M1/M2/all165, other owners/callers, normal product/provider/API/Field/rich/foreign, mutants/formal and final gates remain pending.

## Fresh reader producer bootstrap, Q-S961-INT-350

Independent private G1/G2 contract review283f1b0f reports1defect,0smells,0nitpicks. D1 cites proposed REPORT.md:111/:135/:165/:167 and PLAN-INSERTION.md:103. Whole reader success creates fresh FieldSource slots, while proposed carrier pieces are created only by a later raw Field writer. The first dependency selection at Native41946 and remap composition at Field8129 invoke no such writer. The consumer requires an already existing producer piece, so the mandatory R1/R2 fresh-reader positives have no seeding route. Returning Unknown preserves demand but fails those required positives.

INT registers Q350 under S96.1 F-X353 and adopts selecting an actual lower-private seed from fresh authenticated Read slots into the first real copied producing-Source intersections. Bind operation/collector, exact current facts/Weak and producing-local/copied/output coordinates, then transport flat rows from that real construction. Reconcile Native F333 current-model context at the actual selection if needed. No extra parser, writer or whole copy, latest-read/global history, equal-byte or old-owner shortcut is permitted. Preserve R1/R2/R3 positives and old demand/error rules. G3/G4 cannot hide this G1/G2 gap. Preserve the nonzero packet/review, create a metadata successor and independently reassess before adoption or Source. Sole draft stays716be499. Formal111states unchanged. NextQ351.

Q350 bounded repair adopted after independent pass2 `9afdc074` with0defects,0smells,0nitpicks. Exact P3 append produces sole draft `d1ecd3a1`. Fresh Read images seed the first actual copied producer intersections, with explicit separate F333 installed model/package/Source binding required. G3 allocation/error/work staging, G4 transaction/recipe, F333 adoption and F362 actual provider remain OPEN before Source. This closes the prospective construction defect only, without implementation or formal/final acceptance. Earlier nonzero review and unadopted P2 remain preserved.


## Copied source span endpoint, Q-S961-INT-351

Independent F357 next M2 contract review `bf08d1ff` reports0defects,0smells,1nitpick. N1 cites proposed SOURCE-SPANS1.json:96, which declares SOURCE-SPAN-10 through425373. The pinned integration source ends at425367. The actual425245through425367 copied span has the correct8760bytes, offset and hash. No source bytes or semantic contract are missing.

INT registers Q351 under S96.1 F-X357 and adopts correcting only the documentary end line to425367 and affected metadata correspondence in a preserved successor. Preserve the original packet and nonzero review. The225/359/304literals, three prospective true-append schedules, separate225observation, unchanged147kind32, actual reserve attribution/error priority and all remaining M1/M2/all165 obligations stay unchanged. No Source modification or old pilot rerun follows. Independent pass2 must be clean before contract adoption or new source preparation. Formal111states unchanged. NextQ352.


## Finite duplicate, bypass and restoration campaign

Independent F394 D review `05b948f3`, B review `8328a553` and final restoration review `06f0d0b8` each report0defects,0smells,0nitpicks. D and B compile successfully with zero diagnostics and actually reach their intended original assertions after complete semantic checks. Actual failed vectors are D[2,2,2,1,1,1,1,1] and B[1,1,1,1,0,0,1,1]. Their genuine child/wrapper101 outcomes remain preserved. B also returns the earlier direct/outer/owner-count/order assertions. No arbitrary panic or compiler failure earns sensitivity credit.

Actual independent whole-byte inverses and249-byte checkpoint removal restore Nativeebcf0d03/comments49e5c682 in fresh catalogc1976028, with real changed timestamps and all peers preserved. Fresh final compiler8223f5exit0 has zero diagnostics, discovery853a8fexit0 precedes body70f4c8exit0. All twelve original uncaught paths and full prefix/semantic assertions return, including real T1 saved ZIP/reopen/partial rollback and independent G0/G1 glossary preservation. INT accepts only this bounded actual campaign. D33/B28 totals remain source-only predictions with null observed complete killed streams. Both original after-only partners, internal UV whole outcome, public/A4/A8/A10, whole feature/provider/formal and all final gates remain pending. No formal111state changes.

Q351 finite metadata correction accepted after independent pass2 `d455637c` with0defects,0smells,0nitpicks. Sole draft now includes the unchanged bounded three-schedule append-positive contract and distinct225-source observation. Existing147kind32 and all four old pilot schedules stay unchanged. No Source application/compiler/body grant or formal approval follows. Full M1/M2/all165, other owners/callers/error partners and final gates remain pending.


## Regression test serialization, Q-S961-INT-352

Independent F357 source review `48f2759f` reports1defect,0smells,0nitpicks. D1 cites proposed regression_test.rs:425241/:425371, which define two tests sharing the exclusive gate at425219/:425221 without entry serialization. Ordinary parallel selection can make them overlap and fail for reasons unrelated to the assertions under test. The isolated new selector remains separately valid, with no execution result implied.

INT registers Q352 under S96.1 F-X357 and adopts one shared cfg-only test mutex acquired while disarmed at both entrypoints and held through every schedule and restoration assertion. Preserve the allocator, Scope/gate behavior, lower code and all original assertions. Amend the bounded contract to permit only the shared storage and two entry guards, replacing the prospective whole-old-file-prefix claim with exact remaining-byte preservation and whole inverses. Independently review the corrected source before application, then check both tests together with ordinary parallel test threads. No formal111state changes. NextQ353.


## Simple-field ingress reader, Q-S961-INT-353

The F349 baseline and proposed correction each compile with zero diagnostics, then fail the same first simple-field no-break-hyphen assertion: empty cache instead of U+2011. Retained prototype simple-reader-before.rs:11959/:12912 shows a separate ingress display reader that only handles carriage return in its special-element branch. INT registers Q353 under F-X349 and adopts mapping the same three field-result characters in that existing reader for the existing modeled empty elements. Explicit start/end forms retain their current raw-preservation behavior. Keep existing text/break/carriage-return behavior, properties and source bytes, with no new pass or public API. The isolated correction is in progress. All original acceptance and independent review remain pending. Formal111states unchanged. NextQ354.


## Literal field cache expectation, Q-S961-INT-354

The F349 prototype regression incorrectly requires an optional typed cache for plain unformatted literal text. The existing cached_result_runs contract returns None for that case. Two ordinary public-API checks confirm that simple and complex fields preserve literal U+2011 in their scalar cache while returning None for typed runs. INT registers Q354 under F-X349 and adopts exact Some expectations for the three modeled special elements and None for plain literal text. Keep identical baseline and corrected test bodies and every character, source-preservation, scalar-publication and ordinary Run assertion. This changes the test expectation only. F349 remains draft and all remaining acceptance and independent review stay due. NextQ355.


## Markdown field-piece composition, Q-S961-INT-355

The F349 prototype passes the focused lower, HTML, public visibility/save-reopen and exact seven-case character checks. Its actual original Markdown composition regression still fails66of4642cases at regression_test.rs:407377. The proposed collect_current_field renders each field to a String before its caller appends it as an unmarked piece. This hides marks and code boundaries from the enclosing inline renderer. Adjacent code can become `c``c` and adjacent emphasis can become **a****a**, changing how readers interpret the output. See the isolated markdown.rs:1092/:1166/:1281 and retained actual regression stderr.

INT registers Q355 under F-X349 and adopts keeping prepared accepted field content as pieces with marks until the surrounding inline rendering step. Preserve owner boundaries, inherited properties, hyperlink behavior, current child/parent authority and special-versus-literal semantics. Preserve all4642existing expected results and the seven-case guard. No public API, parser broadening or baseline update. Source repair, fresh compilation, the exact affected regressions and independent review remain due. F349 stays draft and formal111states are unchanged. NextQ356.


## Field hyperlink adjacency, Q-S961-INT-356

Independent F349 Markdown composition pass1 reports1defect,0smells,0nitpicks. The proposed ordered-owner path renders each hyperlink into an empty buffer at markdown.rs:1333, losing the preceding literal exclamation from the existing guard at:895. Source inspection predicts that field text ! followed by a hyperlink becomes image syntax. This is a source finding, not an independently executed case.

INT registers Q356 under F-X349 and adopts preserving the hyperlink rendering context across accepted field segments while retaining Q355 marked-piece composition. Add a real ordered simple/complex field discriminator with literal exclamation followed by a relationship-backed link. Preserve literal text, links, code and mark semantics, all existing expectations and owner boundaries. Do not escape code contents indiscriminately or flatten links. Current source181e37e1 remains frozen until its actual build and affected body results are saved, then apply a distinct repair and obtain a new independent pass. No formal111status changes. NextQ357.


## Imported simple-field hyperlink metadata, Q-S961-INT-357

Ordinary F349 diagnostics on source181e37e1 expose a distinct simple-field conversion failure. The parsed field has an ordered result with a real rId1 hyperlink, and normalization succeeds, but Markdown emits !x rather than literal ! followed by the link. The complex counterpart retains its link and independently exposes Q356 image syntax. These actual observations are retained in q356-preparation-diagnostic stdout/stderr. Neither result is a repaired-product pass.

Canonical crates/rdocx-oxml/src/text.rs:18650/:18651 appends only the simple result's accepted runs and assigns their outer hyperlink index, discarding inner view.hyperlinks. INT registers F-X395 as a separate S96.1 M regression story under Q357, pending design and unclaimed, and adopts preserving admitted inner hyperlink metadata through this accepted projection. Inventory its real consumers, accepted wrappers, nested results, outer-link precedence and paragraph joins before selecting the smallest correction. Keep current field text, marks, accepted revisions, owner boundaries, opaque source and scalar fallback behavior. Prove actual link destination/label preservation, literal exclamation adjacency, code controls, held/current views and save/reopen. Do not hide this gap inside Q356 or waive either field form. The all-design barrier remains. Formal112states now comprise42completed,28reviewed,17approved,15draft,7pending,2running,1blocked. NextF-X396 and nextQ358.


## F-X349 design approval, 2026-11-20

Independent F-X349 contract pass1 reports0defects,0smells,0nitpicks and recommends approval. INT adopts it after bounded actual lower, four HTML, Native visibility/reopen, exact seven-character, complete4642composition and complex hyperlink adjacency checks pass. The plan is approved, unclaimed and not implementation-complete. Preserve every original A1-A7 obligation, source-kind distinction, failed observation, unchanged49baselines and final integrated rider. F-X395 owns the distinct imported simple-field inner hyperlink loss and stays in the sprint union. The all-design barrier remains. Formal112states are42completed,28reviewed,18approved,14draft,7pending,2running,1blocked. No push, main merge or tag.


## Accepted projection shape contract, Q-S961-INT-358

Independent F-X395 contract pass1 reports1defect,0smells,0nitpicks. The proposed control/default-mode recursion expands an existing opaque Field run into multiple result runs, but the plan promises unchanged projected run sequence/count and justifies layout scope as metadata-only. Existing collectors retain the direct control Field at text.rs:18097/:18299. Joined layout consumes the projected shape at engine.rs:5289, so the promises conflict even without an observed rendered regression.

INT registers Q358 under F-X395 and adopts revising the contract to name intentional mode-specific projection changes and qualify their semantic compatibility. Keep original physical handle/run paths separate from flattened export coordinates. Inventory every changed branch, preserve full nested-link coverage and test multi-run field content, effective properties/current authority, drawings, exact characters and joined offsets. Reconcile consumer/risk/HLD/SemVer statements with the actual mechanism. Do not require identical old modes or retain a metadata-only claim for an expanding branch. Preserve the original draft and nonzero review, then obtain an independent clean successor. F395 stays draft. Formal112counts stay42completed,28reviewed,18approved,15draft,6pending,2running,1blocked. NextQ359.


## F-X395 design approval, 2026-11-20

Independent contract pass2 reports0defects,0smells,0nitpicks. INT adopts the revised link-preservation contract, explicit mode-specific projected shapes and mandatory semantic/layout compatibility controls. The original nonzero review and draft remain preserved. F395 is approved, unclaimed and not implementation-complete. F337 and F349 are explicit providers, with actual F349 completion or an approved passed genuine LOCAL checkpoint required before claim. The all-design barrier remains. Complete A1-A9 and all final riders stay due. Formal112counts are42completed,28reviewed,19approved,14draft,6pending,2running,1blocked. No source integration, push or tag.


## Ruby design citations and gate boundary, Q-S961-INT-359 and Q-S961-INT-360

Independent F358 contract pass1 reports0defects,0smells,1nitpick. Q359 adopts refreshing HLD04 nested-owner and retained-Ruby citations to current textual anchors at2677 and2911/2920. Preserve the earlier plan and nonzero report. This citation correction changes no model, API, default, geometry or source contract.

INT separately registers Q360 for contradictory evidence timing in the final adoption paragraph at F-X358-design.md:648. It requires all A1-A18 before design approval, while the same plan at:550 explicitly forbids using final NativeAll/PythonAll/RSS/Word/hash/CI/rider execution to unblock design. A18 is final application qualification. Adopt an explicit local/final boundary: representative B1-B4 mechanism and applicable local acceptance proof remain mandatory before approval. All A1-A18 promises remain mandatory for implementation/final acceptance, with final-only application, installed, full-suite, resource, hash, CI and SemVer evidence run only in the integrated final gate. Do not turn pending local API/source/default/geometry proof into completion or waive any final acceptance. Independent successor review is required. F358 stays draft. NextQ361.


## Iterative Ruby model disposal, Q-S961-INT-361

Independent F358 ordinary COW pass1 reports1defect,0smells,0nitpicks. The staged text.rs:1849 drops paragraph Ruby storage directly, and its run-content disposal branch at:1855 lacks the new natural Ruby case. Those paths bypass the existing iterative checked-disposal frontier for Ruby-owned Field/run children. Shared current/baseline state can defer the problem until its final release.

INT registers Q361 under F-X358 and adopts ownership-aware iterative release for both legacy annotation and natural base/annotation paths, including any last private baseline allocation. Preserve COW sharing and dispose only uniquely owned payloads without cloning or detaching them merely to release them. Baseline teardown is memory cleanup, never physical Source ownership or new input credit. Cover unique/shared, current/baseline and nested ownership using ordinary bounded model unit tests and actual frontier observations. Preserve the two COW assertions and existing deep Field disposal controls. No separate crash harness, process probe, public API or Source quota change is required. Keep the original source, evidence and nonzero review unchanged, then independently review the correction. F358 stays draft with B1-B4 open. NextQ362.


## Ruby typed-source event correspondence, Q-S961-INT-362

The current F358 mixed-run import discriminator establishes genuine original Base RED: compile0, positive discovery1 and body101 with accepted text LMR instead of LBASEMALTR. Its corrected prototype instead reaches InvalidValue complex run typed source cardinality changed before the semantic assertions. The run parser creates natural Ruby content, but complex_field_events still classifies that source child as raw, misaligning the same run's typed items.

INT registers Q362 under F-X358 and adopts aligning the existing event correspondence with the parser's actual typed-versus-opaque Ruby decision. Preserve source order, actual content slots and qualified namespaces. Opaque/unsupported Ruby must remain raw without consuming a typed slot. Do not add a second Ruby parse, source permission, public API, replay shortcut or broad admission rule. Keep the common Base/fixed assertions and failed producer intact, add a bounded opaque-versus-typed control and qualify the actual mixed import/write/text path. F358 stays draft, broader B1-B4 and final gates remain pending. NextQ363.


## Ruby fragment observation context, Q-S961-INT-363

The F358 corrected mixed-run case passes its text, physical-run, bold and exact foreign-marker assertions, then its namespace-aware observer reports producer count0. Retained actual XML contains the expected x:producer attribute and Word-prefixed structure. The lower helper emits a fragment whose caller supplies the Word prefix binding, while the observer incorrectly reads it as a complete standalone namespace context.

INT registers Q363 under F-X358 and adopts supplying the documented enclosing Word namespace to the independent observer. Preserve producer, qualified-parent and exact child-order assertions, actual fragment bytes and all original failures. No serializer change or assertion relaxation is warranted. Qualify a new common-v2 body and observer identically against genuine canonical Base and fixed source, with positive discovery and actual outcomes. Old Base text-loss evidence retains its own producer and is not silently relabeled as the revised test. F358 stays draft with B1-B4 open. NextQ364.


## TOC evidence adoption punctuation, Q-S961-INT-364

The current prose check finds two prohibited prose semicolons in the new F359 bounded-evidence adoption at F-X359-design.md:933 and:937. INT registers Q364 under F-X359 and adopts replacing each with a full stop. Preserve the beforeimage and failed check, correct only punctuation/capitalization and rerun prose and diff checks. This is documentation feedback, not a product or test failure. No formal state or acceptance changes. NextQ365.


## Ruby metrics and painted bounds, Q-S961-INT-365

Independent F358 recursive-layout contract pass1 reports1P2defect,0smells,0nitpicks. The private proposal calls font ascent/descent intervals actual painted bounds, but engine.rs:18119/:18125 consumes FontManager metrics and font.rs:3209 scales face ascender/descender. Those values establish metric envelopes, not the selected glyph outlines. E1 still validly distinguishes advance height9 from metric-containing height13, without proving actual painted descent13.

INT registers Q365 under F-X358 and adopts precise metric-envelope terminology and oracle correction. Preserve the original candidate/report and exact N/D/S controls. Retain E1 and the hard explicit-positive compatibility decision. Actual ink containment needs separate concrete outline or rendered-bound evidence and remains pending. No geometry implementation, new measurement campaign, source/API change or full B1-B4 approval follows this documentation correction. Obtain independent clean successor review before selecting bounded implementation. NextQ366.


## History handover digest transcription, Q-S961-INT-366

Root detects a mistyped history handover digest in the current run-state progress record. Direct SHA256 of the actual immutable handover supplies the correction. Source, manifest, artifacts and six actual passing bodies are unchanged. The old copied value and exact corrected value remain in F359-HISTORY-HANDOVER-HASH-CORRECTION1.json.

INT registers Q366 under S96.1 integration metadata and adopts deriving future recorded digests directly from actual files. Correct only the progress field, retain the earlier value and raw evidence, and do not relabel an earlier observation or rerun unaffected product tests. The independent history runtime report remains0defects0smells0nitpicks in its bounded scope. No formal status or final acceptance changes. NextQ367.


## Nested Ruby visibility precedence, Q-S961-INT-367

Independent F358 layout-source-pass1 reports1P2defect,0smells,0nitpicks. Iterative measurement at private engine.rs:18354 skips a hidden containing run before reaching nested Ruby at:18363. The natural outer path similarly skips at:13205 before dispatch:13377. An actual inner base or rt run with vanish=false therefore cannot override inherited true, despite correct shared resolver precedence. Existing prepared false controls cover bold/italic rather than this traversal failure.

INT registers Q367 under F-X358 and adopts separating suppression of hidden scalar leaves from traversal of actual Ruby owners, carrying the containing context until each child resolves its own properties. Preserve all-hidden/empty-base behavior and unrelated run/Field suppression. Cover nested base, nested rt and natural outer owners with positive child-false and inherited negative controls. Preserve the original checked source and nonzero review, prove actual prototype BeforeFix RED without treating compiler feedback as semantics, then fix/review until clean. No new default/signed/metric/source/Field lifecycle contract is selected. NextQ368.


## Ordinary review path collision, Q-S961-INT-368

Root detects that the two new ordinary F359 property source/runtime reports reused already tracked historical pass1 paths. Initial continuation status had those historical files clean. Preserve both current reports and their exact HEAD predecessors before repair. INT registers Q368 and adopts distinct property-ordinary-source/runtime-pass1 paths for this current epoch, restoring the historical paths to their exact committed bytes with ordinary file writes. No Git history/index operation, custody deletion or source/test change is required.

The complete before/after report copies, exact hashes and mapping remain under Q368-REVIEW-PATH-CORRECTION1. Existing raw commands keep their actual then-used paths, with this explicit relocation map. Current adoption pointers are reconciled. Do not reconstruct old filesystem timestamps or claim an old physical file identity. Preflight file existence and tracked membership before future review path selection. Both genuine review outcomes remain unchanged. NextQ369.


## Natural layout collector empty segment, Q-S961-INT-369

Q367's two nested BeforeFix bodies reach genuine child-false semantic RED. Its natural-owner body instead stops on a collector wildcard during its first negative leg. A separately preserved diagnostic prints the actual item: LineItem::MultilingualText with empty text/glyph/advance/shaping/cluster vectors, zero width and source=None, while normal line metrics remain nonzero. The original child-false positive has not yet been reached. This is a test collector premise defect, not a third product RED.

INT registers Q369 under F-X358 and adopts a narrow observer correction for that proven empty multilingual segment. Assert all available empty-vector/zero-width/source conditions with existing accessors before omitting it from the glyph list. Preserve its actual layout item and metrics, all nonempty/unknown-item failures and original visibility assertions. Qualify the corrected natural BeforeFix test before Q367 product repair. Preserve both initial and diagnostic source/artifacts/raws. No new layout/default/metric/source policy is selected. NextQ370.


## Ruby nested Field publication, Q-S961-INT-370

Independent F358 lower-field-ruby contract pass1 reports one defect, zero smells and zero nitpicks. The current private prototype stores actual typed Fields in Ruby base and annotation runs, but ruby.rs:522 and :690 publish those runs through CT_R::write_xml_role. Its Field arm at text.rs:11103 emits nothing. This is a source-backed omission of modeled content, not an executed imported Field loss. Existing ownership fixtures do not prove imported or reopened Field support.

INT registers Q370 under F-X358 and adopts a concrete container-aware Field writer with matching single-pass reader correspondence before publication readiness. Preserve existing opaque imported shapes and current source/work/error rules. Do not blindly emit paragraph-style fldSimple under run-only rt/base, silently flatten Fields, convert their form or broaden admission. The author source investigation confirms current complex marker runs remain raw rather than typed Fields. The supported complex representation, authored simple disposition, whole-owner descendant-lock policy and returned transcript must receive explicit contract selection and independent review before their implementation. No runtime, full B4 closure or formal status change is claimed. NextQ371.


## Q370 bounded contract selection, 2026-11-20

INT adopts the independently clean F358 publication-disposition and lock/transcript recommendations. Supported new inner Field publication is complete container-qualified complex only, through the existing substantive writer/projector and actual single-pass facts. Newly authored inner simple or selected nested simple wrapper refuses checked publication without conversion. Existing imported whole-raw versus positioned-raw versus typed outer Ruby distinctions remain exact, including partial marker visibility. Simple and complex OUTER cache owners retain their positive lifecycle obligations. New typed recognition and refusal remain explicit compatibility changes in the final union.

Selected Ruby scalar retirement checks actual selected rt/base descendant locks at that Ruby action after prior existing errors. This is not a new global descendant-lock policy. Private full rt/base read facts and real current clone handbacks remain required, with an explicit stop at unmapped namespace-completed raw output. No new public API or allowance is selected. The sole draft plan is being reconciled before source implementation. Q370 and B1-B4 remain open pending actual source and tests.


## Progress prose punctuation, Q-S961-INT-371

The F358 plan revision's first exact two-file prose check reports a preexisting semicolon at F-X358-progress.md:53:471. The author preserves the failed generation and output in ordinary-native-closure/PLAN-REVISION1, replaces that punctuation with a full stop and obtains an exact two-file prose check0. INT registers Q371 under F-X358 and adopts that punctuation-only correction. No product, test expectation, formal status or acceptance changes. NextQ372.


## Historical progress punctuation, Q-S961-INT-372

An exact F359 plan/progress prose check reports one preexisting semicolon in the historical Q311 progress paragraph at F-X359-progress.md:216:710. The general tracked-file check passes separately and does not establish ignored scratch prose validity. INT registers Q372 under F-X359, preserves the beforeimage and actual failed check record, and adopts a one-punctuation full-stop correction. No historical outcome, product, expectation or formal status changes. NextQ373.


## External reference target assertions, Q-S961-INT-373

Independent F359 variation-fixture source pass1 reports one defect, zero smells and zero nitpicks. New M3/M9 checks at prepared Field:26669 and regression:426521 preserve external hyperlink labels without checking their actual anchor targets. Retargeting CurrentChoice to FirstPhysical can retain those labels, bookmark markers, standalone PAGEREFs and the generated entry signature. Repeat equality would compare the already changed first output. This is a missing required assertion, not observed product retargeting or an executed variation.

INT registers Q373 under F-X359 and adopts exact preserved external hyperlink target assertions in both tests, associated with each actual external text/owner outside the generated TOC span. A generated FirstPhysical link or standalone PAGEREF cannot satisfy that check. Preserve every existing premise, desired selector/signature assertion and original control. Keep the26member source packet immutable, prepare the narrow correction separately and require another independent source review before compile/discovery/body selection. NextQ374.


## Private parser metadata classification adopted, 2026-11-20

INT read the independently clean metadata-observation contract review and adopts its bounded private distinction. Actual parser root-attribute/namespace records may carry producer-observed ParserMetadata facts with no Word/Original input, while retained XML keeps its real transport. Observe the actual parser writes and successful slot/allocation, forward only real current clone pairs, and identify actual record consumption in the existing root merge. Final header bytes remain generated by their actual writer with unchanged charges and errors. Ordinary fieldless reads gain no new Field-output demand. No Source constructor, input allowance, persistent model flag or public API is introduced.

The sole draft F358 plan now names the private types/callers, producer/clone/header obligations and exact local controls. Source must compose with the independent display change and stop at uncovered caller/producer or a new retained-input requirement. This selects a concrete contract direction only. Mapping, Q370, B3/B4 and final acceptance remain open pending source and actual tests.


## Discovery completion observation, Q-S961-INT-374

Root issued later list-only discovery commands after the first command yielded a running session and before collecting that session's terminal result. The first and fourth discovery sessions were subsequently collected with exit0, and all four selectors have positive exact membership. No semantic body had started. This did not establish fully serialized discovery completion, so no such claim is made.

INT registers Q374 under F-X359 and adopts waiting for each yielded execution's actual completion before admitting the next compiler, discovery or body. All four subsequent desired bodies were issued separately after the preceding body returned exit0. Preserve the original admission/completion receipts and positive membership instead of rewriting execution history or rerunning unaffected discovery. No source, test expectation or formal status changes. NextQ375.


## Variant control applicability, Q-S961-INT-375

Independent F359 bookmark-variant source pass1 reports one defect, zero smells and zero nitpicks. The prepared selector metadata labels the existing geometry-contract body neutral for all variants. That body requires a real Some7 fragment selection, while M1 deliberately returns None, so it necessarily fails under M1 before a neutral geometry result could be credited. No variant has run and the production patches themselves have no reported defect.

INT registers Q375 under F-X359 and adopts restricting this geometry control to unchanged-production baseline/restoration unless separate per-variant applicability is proved. Preserve its original Some7 assertion. An optional M1 execution would be another eligible-result-omission failure, with no later counter credit. No blanket neutrality is selected for M2/M3. Keep the12member original packet immutable, correct execution metadata separately and independently review it before any variant. Primary ordinary/strictness baselines and actual restored artifact/body evidence remain mandatory. NextQ376.


## F355 predecessor and source readiness, Q-S961-INT-376

The current F355 investigation finds its sole draft still describes F342 pending and Native075as current. Shared sprint/backlog records instead show genuine F342 LOCAL done, and current Native source is6ba. Root read the F342 custody HANDOVER, current status rows and complete investigation, independently checked current source pins and verified0b24731dancestry at HEAD2e9. INT registers Q376 under F-X355 and adopts updating active readiness while preserving original observation pins/history.

F355 stays pending/draft. B1/B2, actual current representative predecessor/fixed evidence, final riders and exact future Base/claim authentication remain hard. The new investigation proposes three UNAPPROVED root-emission methods for a direct-paragraph milestone only. They do not prove full nested owner receipt coverage, wider generated-property provenance or two-pass work sufficiency, and no public API/source implementation is selected by this correction. Independent contract assessment comes next. NextQ377.


## Returned comments raw classification, Q-S961-INT-377

The first ordinary F358 metadata LIB compile exits101 with E0271 at document.rs:7311 and E0308 at :7319. The existing comments writer infers its raw vector from actual retained comment/root maps, while returned_block_inputs and template_read_source_output now carry ParsedWordRawFact. This is a caller composition type mismatch. No test discovery or body ran, and the compiler failure is not semantic RED. Original candidate and actual compiler diagnostics remain preserved in the metadata source/runtime packets.

INT registers Q377 under F-X358 and adopts carrying those actual retained maps through the existing explicit Retained classification, preserving their source identity, old comments behavior, budgets and errors. Inspect affected callers and retain an actual comments control. No metadata authority, new registry, allowance or broad API change is selected. Independently review the narrow correction before rebuilding. F358 remains draft with B1-B4 and final gates open. NextQ378.


## Publication accounting and error-order contract, Q-S961-INT-378

F355 factual investigation and independent review identify two overstatements in the supplemental representative proposal: the existing non-Field census is checked admission arithmetic rather than a cumulative debit ledger, and the proposed scoped signatures do not certify successful earlier current publication for arbitrary callers. The unconditional earlier-child-error promise therefore conflates the new single-call method with Native's immutable two-phase protocol. This is a contract correction, not a demonstrated existing API behavior regression.

INT registers Q378 under F-X355 and adopts preserving existing ordinary admission and real cumulative Field/source/copy accounting, with concrete checked bounds for every additional allocation. The new scoped method direction must state its actual single-call producer order. Native must separately prove same immutable current inputs, successful first emission and actual root association before final publication. No third pass, receipt API, new allowance, universal non-Field quota or changed existing public error order is selected. The exact recommendation is preserved in current-design/CONTRACT-REVISION-RECOMMENDATION.md and awaits independent contract review before sole-plan reconciliation. Existing APIs remain unapproved and B1/B2 require actual composition/funding evidence with hard refusal stops. F355 stays draft. NextQ379.


## Sticky refusal observation scope, Q-S961-INT-379

Actual metadata body2 fails101 at text.rs:32238 after successful compilation. Its new observer calls reserve_inner_xml(0) after the actual new-Field emission lease has ended. The existing helper returns Ok(false) when disabled, so that call does not prove sticky refusal at an active substantive writer. The refused ledger flag was already observed. Preserve the actual failed body and original source rather than changing production limits or old helper semantics to satisfy the observer.

INT registers Q379 under F-X358 and adopts checking sticky refusal through an actual supported reached writer/error path under the correct real scope. Diagnose the exact existing contract before a narrow test correction. No production ledger change, allowance waiver or semantic predecessor RED is selected. Independent corrected-source and runtime review remain required. NextQ380.


## Projected raw-fact correspondence, Q-S961-INT-380

Actual metadata body6 fails101 at document.rs:32969 while returned_run_inputs validates raw kind/length/allocation in the real complex Field projection. The current reader and typed complex projection premises pass, but later returned fact/registry equivalence assertions are not reached. The corrected compiler and17other bodies pass, including both existing comments controls. The entire87member runtime packet preserves actual outcomes and unchanged5567inputs.

INT registers Q380 under F-X358 and adopts investigating actual projector raw producers, current allocations, slot association and genuine clone/merge handback before selecting a narrow correction. Byte equality cannot manufacture correspondence, and validation, source identity, old errors and budgets remain mandatory. No permissive fallback, registry minting, new limit or unsupported caller expansion is selected. The private source stays frozen through diagnosis and independent evidence assessment. Full B1-B4 remain open. NextQ381.


## M4 index-carrier discriminator, Q-S961-INT-381

Remaining-variant preparation finds a real discriminator gap. The current index/XML identity guard at Field:14479 is followed by an independent model-pointer guard at14485. Existing crossed-operation fixtures at30643/30858 also differ in current model pointers, so removing only the first guard can still produce the desired None. Those valid original negatives cannot by themselves prove this exact M4 kill. No variant ran and no product failure is claimed.

INT registers Q381 under F-X359 and adopts a new test-only case using two actual fragment_index results from the same captured operation. Prove distinct index objects, identical actual XML/currentmodel, coherent own positives and crossed actual-fragment negatives, without constructing or editing a carrier or removing the model guard. The exact recommendation is preserved in ordinary-recovery/M4-CARRIER-FIXTURE-CONTRACT.md. Independent contract review, source preparation/review and current desired-body execution precede the separately selected M4 variant. Preserve old source/packets and unqualified M4 metadata. No public API, source permission, quota, baseline or formal status changes. NextQ382.


## Projected Field slots in Ruby transcripts, Q-S961-INT-382

Q370 concrete-callable tracing finds a real postprojection contract gap. The existing projector deliberately emits None Text-fact slots for synthetic Field runs at private text.rs:17425. Paragraph returned facts treat those differently at document.rs:5786, while the current nested Ruby walk at5678 requires Some for every child. Reusing the projector without an explicit registered-Field disposition would therefore fail Ruby handback. This is source-backed next-contract analysis, not an executed imported inner-Field failure or a regression in the accepted20metadata controls.

INT registers Q382 under F-X358 and adopts an explicit strict projected-Field classification in the concrete Ruby transcript/returned contract. Only an actual projected current Field with its real same-operation registration/source/coverage may lack an ordinary run Text transcript. Do not manufacture empty facts, skip arbitrary None, infer origin from value/form, weaken current missing-fact negatives or create an input/budget. Pair read/mutable/clone handling and returned validation with the exact real projection result. The concrete private representation and callers require independent review before source. Q370/B1-B4 remain open and source stays frozen. NextQ383.


## Ruby line projection-record transport, Q-S961-INT-383

Independent Q370 concrete-callable review reports D1. The proposed RubyRunProjectionFacts must reach rt_projection/base_projection, but parse_ruby_content is still specified to return only runs with a per-run Text-fact output. No channel carries the separate line record through both actual parent assignments. This is a private contract-callability defect, not implemented or executed innerField loss.

INT registers Q383 under F-X358 and adopts an explicit private parsed-line result or equally concrete output transport that returns actual runs/full facts/projection together after successful projection. Both rt/base assignments and whole-Ruby raw fallback must preserve atomic successful fact publication. Do not reconstruct, fabricate or silently drop the record. Preserve the reviewed first supplement. Independently review the exact revised private signatures/callers before source. NextQ384.


## Complete Ruby line validation input, Q-S961-INT-384

Independent Q370 concrete-callable review reports D2. validate_field_slot receives one run/index/registry while promising complete coverage cardinality, with record fields private to text.rs. It cannot compare that stored coverage against the actual full current run/fact vectors. Existing outer lengths do not close this missing relationship.

INT registers Q384 under F-X358 and adopts a complete-line validation method with actual current runs and facts before individual None-slot classification, or a concrete equivalent carrying the full actual cardinality. Validate coverage/counts, marked slots, actual Field sources and same-operation registry while preserving strict Some-fact handling and old missing-fact negatives. Reconcile actual Q380 clone handback with the same explicit projectedField classification. No permissive None skip, new origin/registry/allowance or public API is selected. Source stays frozen pending exact revision and independent review. NextQ385.


## GitHub discussion refresh23, 2026-11-20

The requested live gh CLI refresh found12true openissues,6openPRs and237all-statePRs, with no new issue/PR, changed issuebody or changed PRhead since the preserved successfulrefresh19. The one new discussion item is [issue455 comment7050082407](https://github.com/tensorbee/rdocx/issues/455#issuecomment-7050082407), posted2026-11-20T20:39:13Z. It announces a friendly fork fromv0.17.0, continued upstream bug reports and continuing availability of PRs448to454. INT folds this informational context into existing F-X394/Q282. It adds no new bug, reproduction or acceptance criterion. The earlier technical comment6992008027 and Issue455 body are unchanged, so the full saved-body edit/performance contract, all existing acceptance mappings, provider gates and parked scope remain intact. Current payloads/comparison/comment hashes and request outcomes are preserved in the existing intake packet's REFRESH23 supplement. Formal112story states and engineering acceptance are unchanged. No external reply or remote mutation was made.


## Complete returned-input caller inventory, Q-S961-INT-385

Root's whole-lower-source call search finds omitted consumers of returned_block_inputs outside the proposed four-file Q370 boundary: revision.rs:1310 and placeholder.rs:1145/1400/4001. The current helper's proposed added registry parameter therefore requires additional concrete call adaptation. The revision path already has its real mutable work. Placeholder row/textbox paths also have actual work, while select_walk_words needs explicit transport from its work-bearing caller. This is a source-backed contract inventory defect, not a compiler or runtime failure.

INT registers Q385 under F-X358 and adopts extending only the next Q370 private source boundary to the six existing lower files text.rs, ruby.rs, document.rs, content_control.rs, revision.rs and placeholder.rs. The two added files are limited to exact real-registry signature/caller transport and corresponding unchanged-path controls. Reconcile every select_walk_words caller and borrow lifetime. Do not add a default registry, infer scoped authority from role, alter TemplateCopyWork into a new operation or change old ordinary behavior. Preserve both old supplements/reviews. Independently assess the exact revised six-file contract before source. Earlier accepted four-file metadata epochs and their20tests keep their original scope. NextQ386.


## Common Field sequence observer, Q-S961-INT-386

The unexecuted Q370 common-test proposal filters markers, instructions and Text into separate vectors at ordinary common-tests-prep/ADDITION.txt:100 through114. It therefore accepts begin/separate/instruction/result/end with the same independent vectors as the required begin/instruction/separate/result/end. In the imported body, the intended typed-count failure can occur before later reopen, so the claimed preceding raw semantic sequence is not established. No test or product failure has executed.

INT registers Q386 under F-X358 and adopts checking the actual complete ordered per-line event sequence, including surrounding literal Text, before imported typed recognition. Keep the separate intended authored missing-begin assertion first, then require cross-kind sequence after it succeeds. Add concrete observer negatives proving reordered instruction/result fail without changing production, current APIs or expected Field behavior. Preserve the entire original proposal and create a separately pinned corrected common generation for identical Before/Fixed use. No source installation or execution before independent changed-source review.

## Explicit Ruby property observation, Q-S961-INT-387

The same observer records only the outer rubyPr/rt/rubyBase order at ADDITION.txt:29 through32 and88 through90. It does not observe the explicit Ruby property children, their qualified values or reopened properties. All three proposed bodies can therefore miss a dropped or changed explicit property despite their stated preservation contract. This is a test proposal defect, not an executed serialization finding.

INT registers Q387 under F-X358 and adopts namespace-qualified observation of the actual complete explicit property child order and values, plus corresponding reopened current properties when reached. Include concrete missing/wrong/reordered-property observer negatives using retained literal XML. Preserve old tests, production and current20controls byte-exact. Correct only the common test generation, retain its predecessor and independently review before any actual Before qualification. Q370 and all formal acceptance stay open. NextQ388.


## Common observer branch ownership, Q-S961-INT-388

The first actual Q370 common-test compiler41830 exits101 with E0382 at prepared text.rs:32442. In the observer's Start/Empty branch, the fldChar conditional consumes Option<String> line at32423, while a later independent fldSimple conditional also consumes it. Rust does not infer those string comparisons as mutually exclusive. This is a test-only compiler defect. No body, observer qualification or semantic RED ran. The complete failed source29ac, input pins, JSON diagnostics and terminal191b7b remain preserved.

INT registers Q388 under F-X358 and adopts making these two actual tag branches explicitly exclusive with else if, preserving the existing line observation and all test assertions. No unnecessary String clone, production change or allowance is needed. Prepare a separately pinned corrected common generation from the same frozen production4da, preserve both previous packets and compiler feedback, and independently review before installing/rerunning. Keep the same three body names and all old20controls. Actual constructor/observer/serialization/recognition frontiers remain unqualified. NextQ389.


## Existing control registry adapters, Q-S961-INT-389

The selected v3 private registry signatures require actual direct in-module callers to transport their existing operation registry, including calls within several old20 controls. INT's later blanket requirement that every old20 body byte remain unchanged conflicts with those necessary argument adaptations. This is an integrator preservation-contract defect, not a product/runtime finding. The entire new three-body common generation can and must remain byte-exact.

INT registers Q389 under F-X358 and adopts only the necessary old20 call-argument adaptations to pass the same actual existing operation registry. Preserve every old premise, assertion, expected value, negative, observer and sequence. Freeze the original body generation, provide exact path/line/name and focused per-body before/after proofs, and record changed hashes honestly. Do not claim byte-identical old bodies after a signature adaptation. No wrapper, alternate test path, new/default registry, operation, input/source credit or reordered setup is selected. A caller without its real operation registry is a concrete stop. Independently review the complete changed source before qualification. No formal status or Q370 closure follows. NextQ390.


## Arc proposal callable name, Q-S961-INT-390

Independent Arc-sharing contract pass1 reports0defects/0smells/1nitpick. The proposal names Revision::owned_template_text_mut at STAGED-ARC-SHARING-PROPOSAL.md:54, but the actual pinned callable is Revision::template_text_mut at crates/rdocx-oxml/src/revision.rs:930, with its uniqueness access at939. The ownership description remains supported. This is a naming-only supporting-document defect, not a product finding.

INT registers Q390 under F-X355 and adopts correcting that callable name in a separately preserved revision. Keep the original proposal/review immutable, refresh only supporting plan/progress pins with an explicit current acknowledgement, and independently review the corrected note to0defects/0smells/0nitpicks before source selection. No Arc-sharing implementation, equivalence, API, allocation/funding or B1/B2 approval follows. NextQ391.


## Accepted projection internal work, Q-S961-INT-391

Current private Field:13053 scans paragraph content_controls and revisions in accepted_paragraph_owners. append_accepted_paragraph_runs invokes it at every direct-run boundary at13096/13097. accepted_toc_runs also allocates a nested-order HashMap at13044, and inline control/revision appenders have their own boundary scans at13152/13153 and13193/13194. Existing accepted.projection_calls and accepted.emitted_runs at14333 report entry/output counts, without these internal record visits, temporary owner-vector capacities, sort work or map storage. This is a concrete B3/A13 qualification gap. It is not a timing/RSS result or proof that every projection cost is linear.

INT registers Q391 under F-X359 and adopts test-only observation at the actual collector operations, plus one meaningful current-source width regression in the existing field.rs test module. Reuse an already qualified inline Text-control recipe. Vary actual direct runs and actual control records independently, assert typed/captured/current-owner premises and successful complete-fragment selection first, then require each paragraph owner record to be gathered once for that projection rather than rescanned for every boundary. Observe sort work and temporary/reference/hash-entry storage separately so one visit count cannot conceal other costs. Preserve all original cases, source grammar, errors and expectations. No counter constants may substitute for visited-loop observations.

Freeze a separately pinned test-only Before generation and independently review it before compilation. A malformed or unadmitted fixture, compiler failure or earlier selection refusal is not the intended work RED. Only after actual valid-input counter failure may INT separately select an owner-grouping repair that preserves source order and all current controls/revisions/opaque behavior. No production decision, registry, Source authority, quota or new module/file/binary is selected now. Existing namespace/path/other helper costs and full Source/copy/current contract proof remain open. NextQ392.


## Selected retirement descendants, Q-S961-INT-392

Independent Q370 publication/work source pass1 reports1defect/0smells/0nitpicks. In the frozen core packet prepared/text.rs:2498/2509, ruby_retirement_has_locked_field uses a scalar heuristic and cached_fields_in_source_order. That storage accessor can fall back to an original New-source child at8039 even when actual writer branches at7708/7731/28983/29051 select scalar output instead. A middle complex Field can retain locked original childA, replace its current child with unlockedB, then edit that child toC while its scalar/derived value remainsB. The writer selects scalarB, while retirement can incorrectly inspect lockedA. This is a source-backed selection defect under existing Q370, not an executed counterexample yet.

INT registers Q392 under F-X358 and adopts factoring the actual selected cached-result mechanism for this reached retirement action. Do not globally weaken the storage accessor, physical clone/resource graph or source membership to make the predicate pass. Preserve root-lock checks, rt-before-base order, earlier errors and pending-state atomicity. Add an unselected-locked-source discriminator plus a positive actually selected locked-child control using real current operations. Any action-level case must retain a genuine parsed ordered-owner premise, without fabricated ordered_result, preview serialization or a new financing operation. Preserve exact common3 and old27 control semantics/generations, and the original86member source/check packet and failedreview.

Prepare and independently review test-only counterexamples against the frozen current core before selecting a production correction. Constructor/owner/setup failure is not the intended false-lock RED. Root must separately authorize actual lane use and source remediation after the real first stage is retained. Full Q370, source/resource, lifecycle, B1-B4 and formal/final gates stay open. NextQ393.


## Q392 actual fixture frontier, Q-S961-INT-393

INT registers Q393 under F-X358 and adopts a separately preserved test-fixture correction. Actual Q392 Before bodies3c3d2a and42551f both pass their independent real-writer observations then fail genuine parsed ordered-parent storage at private text33193. Neither reaches retirement, so these are earlier setup failures with no intended Q392 semantic RED or selected-lock positive credit. Identify the actual parser/fixture cause using current source, preserve every premise and both complete tests, then prepare only a genuine admitted ordered-parent fixture in a distinct packet for independent review. Never synthesize ordered_result, relax production admission, add an API, change lock selection or finance the action from reference work. Original packet remains immutable. Formal statuses and final gates remain unchanged. NextQ394.


## Q393 related current-control evidence, 2026-11-20

Actual current27 qualification additionally reproduces the same Q393 parsed-owner setup failure in the protected older Q370 scalar control at private text33105, bodyee7b54. Its published natural Ruby alone does not establish the outer needs_current_owner transfer gate. Keep this original body and actualfailure immutable. Any separately selected fixture correction must be explicit, independently reviewed and preserve all lock/action/atomicity assertions. Allold20 and common3 pass in this source epoch, while the scalar control gives no retirement or lock credit. This is the same existing Q393 cause, not a new production remedy or formal status change.


## Grouping actual second consumer, Q-S961-INT-394

INT registers Q394 under F-X359 and adopts source reviewD1. The Q391 grouping proposal changes accepted_paragraph_owners to a one-argument triple result but leaves staged_paragraph_field_source_replacements using the old arguments/pair at prepared Field21937. This is source-derived, not an executed compiler failure. Preserve the complete13member proposal and1D0S0N review. In a distinct successor, adapt this actual second consumer to gather once and consume grouped owners in its existing boundary order before direct-run source replacements, preserving next_run span skipping, recursive revision/control replacement and first-error order. Census every actual helper caller. Keep common/body/oldcases byte-identical, no broader nested-collector redesign. Update the source-only scope to name allthree functions, independently review before installation/compiler, and retain storage/global-work limits. Live18125 remains unchanged. Formal statuses unchanged. NextQ395.


## Scalar fixture draft marker API, Q-S961-INT-395

INT registers Q395 under F-X358 and adopts correction of the Root-authored Q393 older-scalar fixture draft before review/compiler. Its prepared text33106-33111 guessed CT_P.bookmarks, marker.is_start fields and plain integer ids. Actual source uses CT_P.bookmark_markers, marker.start and optional ids, as the already qualified Q392 helper demonstrates. This is a source-derived draft mismatch, not a compiler failure or semantic RED. Preserve the complete initial10member packet unchanged. Prepare a distinct successor using the actual current fields/types, preserve every original scalar lock/action assertion and other29-body policy, then obtain independent source review before installation. No production or formal status change. NextQ396.


## Source-selection prose correction, Q-S961-INT-396

INT registers Q396 under F-X358 for the one prohibited prose semicolon in the Root-authored bounded source-preparation selection. Actual prose_check97b5cf reported plan line916, with no product or compiler implication. Preserve the complete prior plan in Q396-prose-before-plan.md, replace the semicolon with a full stop and rerun the scanner. This is a metadata-only correction, with source scope and every pending gate unchanged. NextQ397.


## History report tag accounting, Q-S961-INT-397

INT registers Q397 under F-X359 and adopts correction of the Root-authored post-run history reporting reducer. Actual reducer0d246f asserted120repeat records from144total and24admissions, omitting the24separate final RESULT records. Raw body-12.stdout retains24ADMITTED,96REPEAT and24RESULT records, with four real rounds perrow. The whole publichistory body and allotherREGbodies had already passed. Preserve this metadata feedback, count actual tags and finalresults, keep exact144receipt equality against the historical baseline, then seal accurate evidence. No source/test expectation, outcome or formalstatus changes. NextQ398.


## Reducer wrapper status provenance, Q-S961-INT-398

INT registers Q398 under F-X359 for the review provenance wording at current-reg-runtime-pass-1.md:35. It labels terminal0d246f exit1, while the enclosing exec tool actually reported0 after a later successful shell preflight. The Python reducer visibly failed with AssertionError and its child exit1 is inferred, not separately captured. Preserve original packet and pass1 report. A fresh independent corrective pass must distinguish observed enclosing status from failed child diagnostics, retain all12actual successful bodies and accurate24/96/24history evidence, and grant no semantic RED. Later transcript-derived clarification is preserved separately. No source, tests or formal status changes. NextQ399.


## Parsed scalar-update admission regression, Q-S961-INT-399

INT registers Q399 under S96.1 F-X358 from actual identical P0/P1 historical/current qualification. Historical pre-core compiler64789/5ef913 and bodies3efe0c/26be4f pass, including P1 public source_replacement Some728 after only pending cached_result B. Current compiler62692/9abb3a and unchanged P0 body642a0f pass, but identical P1 body493136 exits101 at actual public writer MissingElement nested cached field spans in owning complex field after genuine unlocked Parsed construction and pre-unwrap pending/held preservation. This is an actual admission regression, not a lock finding or new final scalar-versus-Ruby policy. Preserve both sealed packets and exact common bodies, independently assess runtime provenance, then trace the richer Ruby child discovery against actual retained source-span correspondence and select the smallest repair preserving existing admitted input, source/work/first-error and atomicity rules. No typed-cache workaround, permissive count skip, fabricated Source identity, new allowance or public API is selected. No production repair before a concrete independently reviewed contract. Full F358/B1-B4/formal/final gates remain open. NextQ400.


## Nested control qualifier namespace context, Q-S961-INT-400

INT registers Q400 under S96.1 F-X355 from actual Batch B Beforebody5eea86. Compiler77832/0eecdc and exactcatalogue43843e pass. The table functional row completes, but control saved-XML reopen fails full CT_SdtPr equality atNative59127 before mutation: the original literal supplies only w while actual CT_Document root_start emits w/r/mc/wp, and private source_prefixes retains that real parse context. Drawing and final retention gate are unvisited. This is qualifier feedback, with no intended structural RED, Candidate result or product defect claimed. Preserve the original23member sourceprep and14member actualBeforepacket. Recommend independently assessing a minimal common-fixture correction that supplies the actual normal writer root bindings in the original input from the start, so full property equality remains substantive without removing private metadata checks. Keep all row payloads, every property/ownership/byte/mutation/reopen assertion, old25/threecommon and production exact. Separate revised source and review before rerunning actual Before/Candidate. No namespace cleanup, product writer change, new source allowance or B1/B2 approval. NextQ401.


## Observer qualification launch preflight, Q-S961-INT-401

INT registers Q401 under S96.1 F-X359 for Root execution metadata. The launch preflight assumed list-shaped files but the authenticated observer roster stores a path-keyed map. Python at tool2b6bad failed TypeError before any plan append, source installation or runtime-directory creation. A following prose scanner masked enclosing status as0, then output redirection at98d25e failed1 before cargo could start. No compiler, body or installed source change occurred. Preserve feedback, explicitly normalize the authenticated roster shape and use set-e with dependent operations gated on actual preflight success. Do not alter tests, expected counters, source inventory facts or original sealed packets. Formal statuses and product behavior unchanged. NextQ402.


## Local copy/storage evidence standard, Q-S961-INT-402

INT records Q402 under S96.1 F-X359 as an answered contract disposition for independent closure review, not a new product defect. Root read the complete current-closure-census HANDOVER/CENSUS and authenticated its three-member packet adc337bdc8d550d0dbaa9d2195045a9b2ef43289a69dad7e7ad74a06a63d4318. Adopt the existing A13 input-and-occurrence-bounded local standard. Require each changed producer and actual operand/lifetime to remain explicit, actual reached traversal/path/namespace/name/reference-vector observations, unchanged Source/copy/role controls and original refusal/atomicity semantics. No numerical aggregate ordinary-copy budget, allocator factor, universal peak or global XML-linear promise is added or claimed.

The changed grouping gathers n actual owner records per reached paragraph invocation and retains its real tuple/reference vectors and deterministic sort work. Reference capacity, recursive overlapping owner-vector lifetime, sort scratch and allocator rounding remain distinct from the improved measured candidate visits. Keep source algebra over every reached capture, owned model staging, name materialization, conditional patch/reopen/recursive rebuild, provisional/final/package/placeholder copy, writer head/block/tail assembly and cache/frame occurrence. The index borrows its actual captured XML. Do not replace repeated occurrences with unique-input bytes or sum separate61frames into one operation/peak. Existing scoped reservations and Source7 remain their own producer-bound proof, without assigning fictitious ordinary ledger debits or output-as-Original credit.

The original local promise is bounded changed work with actual traversal/copy observations and no hidden added materialization or quota renewal. Actual endpoint-fold/geometry/grouping comparisons, property/current REG/history and eight nested/path frames plus the enumerated unchanged ordinary producer algebra support that finite claim. Exact whole-operation ordinary copy totals, allocator peak, cross-consumer cumulative resource proof and quiet-window timing/RSS stay named final F286/Source/resource riders. Their absence is not relabeled measured success. No additional fixture, blanket mutant rerun, counter/API, ordinary global ledger, quota or Source operation is selected solely to produce a stronger unrequested claim. A later changed producer or new stronger claim must name its exact missing quantity before any additional observation.

Independent local closure review must verify this disposition does not weaken A13/B3, census applicability and all A/P/B obligations before design approval. All formal provider/actual claim-Base ancestry/content, HLD04/10/12, scoped/fmt/strict clippy/prose/adapters, independent implementation microscope and final installed/Word/hash49/host/F321/F286/verify/review/close remain explicit. Formal status stays draft. NextQ403.


## Recursive source-coordinate handback, Q-S961-INT-403

INT registers Q403 under S96.1 F-X358 and adopts Q399 correspondence-contract-pass-1 D1. ParsedRubySource ranges belong to original FieldSource raw_xml, while the actual recursive rewrite builds a cropped/concatenated isolated buffer and calls the updater with the original Field. The proposed map parameter does not rebase those descriptors. Preserve the complete original proposal/review. Specify an explicit immutable descriptor view or actual selected-source-piece transport for recursive isolation and final crop, carrying original weak facts and complete contiguous subtree coverage through the exact same ranges used to construct bytes. Preserve old immediate Field identity/first errors. No byte/ordinal search, reparsed equal owner, count skip or guessed coordinate shift. Independently review the revised concrete handback before source preparation. This is contract incompleteness, not a new executed shared-run product failure. NextQ404.

## Complete byte/map producer continuation, Q-S961-INT-404

INT registers Q404 under S96.1 F-X358 and adopts the same review D2. The proposed nested updater/map return omits exact later legacy, instruction and typed-cache map interfaces: real legacy rewriting drops its produced map, recursive instruction/cache edits return bytes, and one parent continuation clears updated_word_map. A length-changing producer cannot carry an earlier map into scalar/lock/final publication. Specify every reached producer map-aware signature and byte/map caller flow, or prove a precise current selection boundary excludes it from this repaired carrier. Keep ordinary map absence distinct from required scoped output authority, exact crop coordinates, all actual reservations/synchronous leases and old error order. Preserve existing current semantic equality, broad discovery, Q392 selection and source roles, with no new operation/allowance or equality-derived map. Original proposal, actual Q399 failure and review remain unchanged. No source/execution lease until independent revised closure reaches0defects0smells0nitpicks. NextQ405.


## Terminal applicability source citations, Q-S961-INT-405

INT registers Q405 under S96.1 F-X355 for three adjacent-statement citations in Root-authored terminal-frame supporting FACTS.md. Numbered canonical source locates the kept-root argument atNative11777, reused retry11797 and terminal None arm11798. Preserve original three-member packet and correct only those citations in separately sealed FACTS-V2 plus correction supplement. The successful frame producer invariant and all runtime/source limits stay unchanged. No product, test, terminal fallback execution or B1/B2 result is claimed. Independent assessment of the current corrected source-backed applicability note remains required, with no branch deletion or synthetic positive selected. NextQ406.


## Temporal qualifier unaffected owner oracle, Q-S961-INT-406

INT registers Q406 under S96.1 F-X355 and adopts staged-arc-field-source-pass-1 D1. The two new success tails accept reopened ordinary text by substring, which can miss duplication, suffix changes or relocation while Field/cache and retained buffers remain correct. Preserve original25member preparation and1D0S0N review. Strengthen only those reopened tails to exact unaffected ordinary text and untouched revision at actual qualified/typed owner positions against fixture expectations, preserving current selected/sibling Field assertions and every original donor first pipeline/reserve. Do not use full private-metadata model equality across reopen or normalize source to force equality. This is a test-oracle gap, not an observed production corruption or executed body failure. Retain all old25/fourcommon/production and prepare a separately pinned revision with full inverses/derived inventories for independent source pass2 before any compiler. Later pending-shape admission/funding remains unproved. NextQ407.


## Terminal note error timing, Q-S961-INT-407

INT registers Q407 under S96.1 F-X355 and adopts terminal-frame-applicability-pass-1 N1. Its domain-specific terminal-arm conclusion is supported, but the supporting note overstates Source errors as preceding successful frame production. Actual scoped composition/declaration/repeat/finish demand follows the successful frame and propagates Err without returning serializer None. Preserve original packets/report, correct only that sentence in separately sealed FACTS-V3/error-timing supplement and independently review to0defects0smells0nitpicks. No product error, runtime fallback/zero count, branch deletion, waiver or funding/B1/B2 result is claimed. NextQ408.


## Temporal model-row selected cache frontier, Q-S961-INT-408

INT registers Q408 under S96.1 F-X355 from actual CBefore modelbody2a5741101. Compiler34209/5a1358 and exactcatalogue4ca3e2 pass, unchangedreturnedreaderbaseline5c22670. Actual model first donor/capture/pending INNER next1 edit and same-operation checked writer return Ok1432, with pre-unwrap pending/original/oldowner checks reached. Reopened selected INNER is new1, not expectednext1 atNative59284. Later unaffectedtext/finalretention checks unvisited. This is an unresolved writer-selection/qualifier-contract frontier, not an inferred product corruption or intended Arc-retention RED. Preserve sealed actualBefore/source/control histories, independently assess provenance and trace actual parent cache/result selection before choosing any changed expectation or mutation mechanism. No parent refresh, new preparation/ingress/allowance or guessed output policy. The independent read row completes all common actualwriterOk580/currentnext/oldSource/ownertext/reopenchecks before its intended finalretentionfailure, with its own finite result retained. Model remains open, no wholeC/funding/B1B2/formalclosure. NextQ409.


## Model first-stage owner attribution, Q-S961-INT-409

INT registers Q409 under S96.1 F-X355 correcting Root Q408 narrative and sealed RESULTS attribution. Actual retained Source tuple59174-59176 puts OUTER cached_result atindex3, INNER atindex6. FailureNative59284 observes reopened OUTER new1 versusexpectednext1. INNER assertion59285 is unvisited and its actual value is not established. Preserve original18member runtimepacket/rawlogs and use separately sealed Q409 correction for all future assessment. No test/source/outcome/expected-policy change or product finding follows. Q408 remains actual parent-selection/qualifier diagnosis, with preunwrap checks and independent reader contrast intact. NextQ410.


## Nested field declaration citations, Q-S961-INT-410

INT registers Q410 under S96.1 F-X357 and adopts full-family-contract-pass-1 N1. The independent assessment reports0defects,0smells,1nitpick. Five nested inventory declaration_line values point to their struct header rather than first field. Preserve original10member9e4dc777 and the complete ended review. Correct only CT_PBdr.top369to370, CT_Tabs.tabs741to742, CT_TblPPr.left_from_text790to791, CT_TblBorders.top269to270 and CT_TblCellMar.top476to477 in a separately sealed supplement. Keep every165 field disposition, all23 nested rosters, contract/API/reader choices, source and runtime identities unchanged. Independently assess the actual correction before claiming a completely clean contract pass. No product finding, source grant, formal status change or rerun follows. NextQ411.


## Table and cell writer citation attribution, Q-S961-INT-411

INT registers Q411 under S96.1 F-X355 from the residual contract author's static follow-up. The ended direct-component packet's caller matrix at OWNER-START-CONTRACT.md:125 interchanges CT_Tbl and CT_Tc writer references. Canonical lower table.rs:2770 is CT_Tc, :3216 is CT_Row and :3751 is CT_Tbl. Preserve the original5member801accdb and ended component review. Correct only that supporting source attribution in a separately sealed supplement and independently assess the correction. The actual table/cell nested-start barrier, five-method proposal and all product/test/source/runtime identities remain unchanged. This is a citation defect, not a new product fault or full B1/B2 closure. No source grant or runtime rerun. NextQ412.


## Current QName provider recommendation, Q-S961-INT-412

INT registers Q412 under S96.1 F-X357 and adopts sole-plan-reconciliation-pass1 N1. The new governing preface keeps F357 as the sole Core QName export owner, while its copied detail still recommends a separate provider. Replace only that stale detailed recommendation with the selected F357-owned route. Preserve genuine provider completion and integrated ancestry for F355, batch graph reconciliation, no duplicate export and all source/API/formal limits. Preserve the original reconciliation packet and ended review. NextQ413.


## Governing source alias definitions, Q-S961-INT-413

INT registers Q413 under S96.1 F-X357 and adopts sole-plan-reconciliation-pass1 N2. The copied current detailed contract omitted its source alias definitions and used an unqualified ROOT-DIRECTION reference. Add the exact source key and original/corrected supporting packet paths beside the governing section, and fully qualify that direction reference. Preserve all165 fields, nested work lists, algorithm, source/runtime identities and final debt. Independently assess both metadata corrections without source or runtime reruns. NextQ414.


## Replay zero-row fixture inventory premise, Q-S961-INT-414

INT registers Q414 under S96.1 F-X393 from actual R1 bodyd20ff3 exit101. Own compiler63366/4c1c67 exits0 with zero diagnostics and catalogue4195d5 positively discovers the exact selector once. The first disabled count0 donor succeeds with5739bytes, operation and inventory succeed, then actual programitems1 differs from expected0 at template.rs:6149. Parsing, evaluation, replay, observer and the final zero-copy assertion are unvisited. This is a qualifier premise defect, not intended duplicate-copy RED or a product regression. Preserve the original15member8276108f source and actual18memberb62cdfec runtime.

Adopt tracing the actual default section/preserved-node inventory and preparing a genuine section-free ordinary0/1/8fixture before its initial save when source facts support it. Keep the exact intended item counts, every Source/byte/backing/held-state assertion, disabled/enabled pair and final decision ordering. Do not repin0to1, omit the empty control, count a preserved structural node as an ordinary paragraph or hide an earlier error. A separate source correction and independent changed-source assessment precede new compilation/body. Existing required real copies remain. Formal status and provider acceptance are unchanged. NextQ415.


## Fresh closure Before and Fixed oracle separation, Q-S961-INT-415

INT registers Q415 under S96.1 F-X355 and adopts fresh-closure-fixtures-contract-pass1 D1. The supporting CONTRACT.md:52 requires one saved positive declaration both present and absent without a separate Before receiver. Preserve the original3member1100f533 and ended independent review. Make the actual conservative presence/origin receipt Before-only, retained with its exact source epoch. Define satisfiable unchanged common semantic/held/producer/neighbor checks and final Fixed absence against a concrete receiver/reference, with exactly the one qualified attribute delta. Successful Fixed deletion must not fail a common presence gate. Preserve fresh fixture names, genuine producer qualification, necessary/producer declaration controls, unknown original V7 and all whole-domain/source/resource/formal barriers. No fixture source, executed RED or API approval follows. Independently assess the corrected contract before source selection. NextQ416.


## Fresh closure qualified child order, Q-S961-INT-416

INT registers Q416 under S96.1 F-X355 and adopts fresh-closure-before-source-pass1 D1. Prepared ADDITION.rs:92/148/242/262 counts pict/shape/outer occurrences but omits the qualified affected child-owner order and text-to-run association required by the adopted contract. Swapping text and pict runs could preserve its existing aggregate/common/convergence/presence checks and qualify an unrelated conservative C. Preserve original15member3dcc874f and ended review. Add exact qualified saved/reopened owner sequence and text/pict association before any conservative presence/reference qualification, including the rebinding row's actual extra outer child and typed pBdr. Keep all literal inputs, old tests, actual producer/error/sourceepoch and no-R/no-Fixed boundaries. Independently assess the source correction before live apply or compilation. No executed result or new product fault is inferred. NextQ417.


## Deprecated fresh qualifier attribute decoding, Q-S961-INT-417

INT Actual F355 compiler57504/5e0a28 exits0 and reports four new deprecated decode_and_unescape_value warnings in prepared Native59091,59211,59230 and59240. Register Q417 under F355. Preserve actual build/diagnostics and source39. Adopt the existing repository decoded_and_normalized_value XmlVersion::Implicit1_0 API for these literal fixture observations after exact semantic/source assessment, with no blanket allow attribute. Preserve all assertions and expected namespace/producer/paraId values. Strict warning-free qualification remains pending. NextQ418.


## Fresh changed-paragraph save common refusal, Q-S961-INT-418

INT Actual inherited, necessary-rebinding and pBdr Before-only bodies cac3e4,2653b5 and6f73d7 exit101 at Native59394 when first changed public to_bytes returns Other cannot identify retained p nested namespace owner after mutation. Their actual input/model-root and independent no-op checks pass, but first changed output and all later common/reference assertions are unvisited. Register Q418 under F355. Preserve exact public alignment edit, literals, raw failures and source/artifact. Adopt independent actual runtime and source attribution of the retained-owner association/first-error path before remediation. Do not weaken a guard, change the edit to avoid the case, label this intended closure RED, or claim a product cause/held-state success before proof. NextQ419.


## Producer control unused parent binding premise, Q-S961-INT-419

INT Actual producer-attribute body4fb249 exits101 at Native59436 after all common saved/reopened/qualified-order/producer/neighbor/semantic/held/convergence checks return. The final blanket parent v expectation sees None instead of SomeVML. Register Q419 under F355. The adopted control requires its producer attribute and necessary local binding, while an unused parent declaration is not its namespace-reduction positive. Adopt independent source-backed correction of that control-only parent premise, retaining exact producer namespace semantics, local required declaration, full structural/raw/held controls and every positive/necessary-binding assertion. No output/reference repin or changed product serialization is permitted. NextQ420.


## Existing primitive receipt operands, Q-S961-INT-420

INT registers Q420 under S96.1 F-X355 and adopts q418-owner-association-contract-pass1 N1. CONTRACT.md:47 labels an owner-loop index already computed, while canonical Native document.rs:4849 iterates owners without an index. Omit that receipt field rather than add enumeration, a search or bookkeeping. Retain literal leaf codes and only the candidate lengths/ambiguity flags already computed at the reached branch, with unchanged error construction/order. Preserve original3member73edda5c and ended review, and independently assess a separate metadata-only correction before any instrumentation source selection. No guard, source/API or execution grant follows. NextQ421.


## Overlapping public-root metadata ownership, Q-S961-INT-421

INT registers Q421 under S96.1 F-X353 from the scalar transaction author's cited design analysis. Adopted G3-B2 closure CONTRACT.md:9/11 selects one registry scalar frame with save/restore, OWNER-CONTRACT.md:40/42 retains matching scalar work/registry frames, and sole plan:812/816 adopts that sketch while leaving concurrency unproved. Two overlapping roots on the same registry can interleave A installs a, B saves a and installs b, A restores None, then B restores ended a. A serial mismatch detects lost association but cannot deliver A's pending failure. This is a prospective design-feasibility finding, not an executed concurrency result or shipped regression.

Adopt replacing singleton save/restore ownership with an explicitly borrowed stack-owned private frame per independent public root and finite private join/output/emission handbacks. Keep the existing checked shared serial allocator and shared entitlement mutex. No TLS, per-frame heap token/Arc/registry, new public API or second ledger is selected. Actual type/call graph, lifetime threading, ambient transport/prepaid/capture slots at canonical text.rs:3516-3549, reentry, concurrent callable feasibility and old Result/partial-effect/error order require exact proof before Source. Do not declare serial checks or nesting-only tests sufficient. Preserve original packets/reviews and all G3/G4/F333/F362/local/final gates. NextQ422.


## Unavailable frame identity versus serial exhaustion, Q-S961-INT-422

INT registers Q422 under S96.1 F-X353 from the routing author's cited design analysis. The scalar-lock-transaction CONTRACT.md:28 says identity None means exhausted/unqualified with pending Size. Canonical revision.rs:886-890 permits absent read_context or an expired registry and continues with input=None, then can parse/install/clear/COW and return old Ok at891-899. Repeated access after context clear at898 is another valid no-context route. Applying the proposal literally would synthesize Size for an old legacy success. This is a prospective contract/routing defect, not a shipped or executed failure.

Adopt distinct Local/Unavailable routing with identity=None and no pending failure, Ready with an actual registry/checked serial, and actual Exhausted with pending Size. Merge allocation/size failures only when genuinely reached. Metadata call identity remains separate from immutable Field identity and eligibility. Keep actual old kind/parser/install/clear/COW/Result order, complete-owner failure handbacks and no-registry/no-Word behavior. No global allocator, frame heap, TLS or public API is selected. Preserve original four-member76c7d9ea and ended independent review, and independently assess the correction with its actual caller/type routing before Source. NextQ423.


## Review packet member-count attribution, Q-S961-INT-423

INT registers Q423 under S96.1 F-X353 from Root reading the ended frame-routing-scope contract pass1. Its Authentication and census paragraph says manifest56b1 authenticates four members. The immutable MANIFEST.json actually lists five members, including ROUTING-CENSUS.json. The packet and author handover are correct. This is a review-report attribution nit, not a new source/routing fault or invalidation of the five authenticated files.

Adopt a separately cited review correction authenticating five members, preserving the original ended report and substantive assessment. No product, authority, input, result or formal status changes. Source/type/borrow and full routing qualification remain pending. NextQ424.


## Canonical read activity attribution, Q-S961-INT-424

INT registers Q424 under S96.1 F-X355 from independent source-root-full-domain-contract-pass1 N1 at the immutable CONTRACT.md:3. That declaration says no source was accessed, but the read-only source-backed assessment inspected canonical source. Adopt the exact correction: canonical source was read, no source changed, and no private live tree, target or Rust execution was accessed. Preserve the original packet and ended review. This is an activity wording nit, not a product fault, new execution or substantive architecture change. A separately sealed correction and independent pass2 must close it. All domain/API/error/funding/source/formal gates remain open. NextQ425.


## Final provider callable selection, Q-S961-INT-425

INT selects the complete proposed lower public surface from semantic-design-closure-assessment CLOSURE-MATRIX.md M1. The exact added signatures are the shared bookmark_reference_instruction_target and bookmark_reference_edits, ScopedWordOperation::compose_sources_with_retained_note_fields, consuming rewrite_reference_source and enter_template_story(&mut self, original_part: Option<&str>). Existing core capture_element becomes generic over its two real BufRead inputs, with the unchanged mapped-capture API and actual shared event loop. No new public frame, lifetime-bearing carrier, Python/WASM binding or hidden SemVer exemption is selected. These are design contracts, not available canonical functions.

The story setter resolves Some only against the actual frozen part_names and stores the selected original index in the same normalized ledger that decides exact-key consumption. None or an unknown name clears it. It uses the existing mutex and adds no allocation, cloned name, parsing, lookup authority, Result, error, grant, serial or input enrollment. It is only a necessary filter. Actual producer/facts/key/demand/copy qualification remains independently required. F333 resolves the genuine expanded original before calling, clears at the normal boundary and abandons the private candidate/operation on failure. No independent authoritative duplicate state or guard framework is added. HLD03/04/10/14 and final three-host SemVer/F321 remain mandatory. Root adopts the INT recommendation without a user question under the standing ruling. Final combined independent contract assessment remains due. NextQ426.

## Final entitlement and metadata growth selection, Q-S961-INT-426

INT selects operation-local HashMap<OriginalFieldKey, CreditTotals> under NormalizedOutputWork, with checked unused exact-key balance only. Fully stage each new owned physical tuple key Vec with checked count/width/isize and fallible capacity before copying. Reserve the actual destination HashMap before inserting a missing key or mutating counters. Existing-key balance updates allocate nothing. Keys are bounded by the actual existing interned OriginalFieldKey set, not historical destinations or materialization count. No whole-map rollback clone, new origin table, part pool or mutable facts is selected.

For new producer/image/demand/recipe/touched/suffix vectors and prefix strings, check the real requested geometry and grow fallibly before copying/inserting. Geometric requests use max(required, checked_double(previous_requested)) after checked element-width and isize limits. Track requested growth separately from actual allocator capacity. reserve_exact requests that goal and does not guarantee exact capacity or an allocator multiplier. Actual rows are bounded by the real producer/event/copied-piece/image fragmentation and touched existing owner sets. Stop disposable metadata allocation after Pending. Preserve actual parser storage, simultaneous old/new buffers, leases, cumulative copy demands and dead-row retirement. No larger quota or universal OOM guarantee is selected.

New allocation/size failures use actual ProducerMetadataFailure Allocation/Size with Size dominance and the adopted G3 complete-old-owner priority. They never become Unknown. Existing BTreeMap/Arc infallible allocation limits remain disclosed. Actual capacities/high-water, checked growth, resource sufficiency and absence of a fallible postcommit step remain implementation/acceptance evidence. The G4 one-buffer staged commit and all old error/partial-effect rules remain unchanged. Root adopts the INT recommendation without a user question under the standing ruling. Final combined independent contract assessment remains due. NextQ427.


## Recoverable metadata reserve callable, Q-S961-INT-427

INT registers Q427 under S96.1 F-X353 from final-semantic-contract-pass1 D1. The selected M2 paragraph named infallible reserve_exact despite requiring recoverable metadata Allocation/Size handback. Adopt try_reserve_exact for actual needed new Vec/String growth, with checked additional = requested_goal - current_len, not a total capacity passed as an additional count. Existing sufficient capacity needs no growth request. Preserve checked count/element-width/isize bounds, requested versus actual capacity, destination-before-copy staging, G3 complete-old-owner priority and the disclosed existing BTreeMap/Arc infallible limits. This corrects a prospective callable contract, not source or executed runtime. Original closure matrix6407561b and ended pass1 remain immutable. Independent finite pass2 must assess this correction before final design closure. NextQ428.


## Shared map cursor transaction contract, Q-S961-INT-428

INT registers Q428 under S96.1 F-X358 and F-X353 from simple-final-callable-contract-pass1 D1 at CALLABLES.md:30. Proposed record_chunk_map returns only a map and retains live mapped.consumed/next and payload.next mutation from PARTIAL12 text.rs:4132/4167 before later map/capacity completion. The same normalized writer is governed by F353 scalar transaction CONTRACT.md:128-132 and sole plan:1016, which stages those advances until its actual G4 commit. This is a prospective combined-contract conflict, not a shipped fault or invalidation of the separately passing31 Complex feedback tests.

Adopt one shared substantive map preparation with explicit staged numeric progress handback. Its qualified normalized owner applies progress only at the real G4 commit after required map/capacity/owner/balance staging. Its observed ordinary owner applies progress once for its actual successful byte write under its complete-record Pending policy. Preserve reached old partial cursor effects on old-only error branches rather than impose universal rollback. Keep immediate old map io::Result errors, F353 ProducerMetadataFailure/map Pending and F358 correspondence Pending distinct, with exact capacity/failure handbacks and actual creator ownership. No extra parser/writer/scan, public type, operation, ledger, callback framework, input, work allowance or all-ordinary fallible-allocation policy is selected.

A separately authored exact private-signature/branch correction and independent pass2 precede combined contract/source selection. Original six-file Simple packet and ended review remain immutable. Existing F358-only arrays retain their disclosed allocation domain, while actual F353-added shared metadata retains selected recoverable staging. All hard controls, mandatory positives, B1-B4/Source/local/formal/final gates remain. Root adopts the INT recommendation under the standing user ruling. NextQ429.


## Two-domain publication surface selected, Q-S961-INT-429

INT selects the bounded concrete Direct/TableCell target enum and five shared publication methods from two-domain-public-surface-feasibility CONTRACT.md, plus its separate sixth birth reader. The two real forms justify the enum. TableCell output is the whole actual table, with additions only at its real selected CellContent paragraph invocation. It is not standalone nested output, a generic path framework, Source authority or a public work carrier. Count both the borrowed target enum and opaque session as new public types, and all six methods for HLD/API/three-host SemVer/F321. Do not expose private WordOwner. Preserve F357 as sole QName export owner.

Select the eight-existing-file prospective minimum: lower document/text/table, Native document/table/paragraph/html/odt. HTML/ODT edits are actual absent-context wrapper constructors, not importer semantics. Use the public document-module path, with no required root reexport or new source file/module/crate/trait. Actual borrow/layout/auto-trait/cost and broader source-domain proof remain required. This is bounded design selection, not SourceReady, final public API approval, an implemented function or full A5/A6/B1/B2 closure. Independent combined assessment remains due. NextQ430.

## Deferred source-root read metadata policy selected, Q-S961-INT-430

INT selects the proposed nested read Result for the two finite observed domains. The outer Result remains the complete existing document reader Result. New observation Allocation becomes payload-free lower Io(OutOfMemory), checked Size/geometry becomes lower Io(InvalidData). Preserve the first new pending failure and stop disposable observation allocation while the actual old parser continues. Existing parser and infallible Arc allocation behavior remain old. No silent absent-row fallback or invented source authority.

Native fresh ordinary opening carries the pending inner Result through all existing package-open Results, identifier scanning, actual optional opening serializer with its unchanged .ok() behavior, and construction of the same old successful opened state. Only then propagate new metadata failure through existing Native Error::Oxml conversion. Old reached parser/package errors retain priority. An old successful open can become this explicit new metadata error. Do not expose it immediately after CT_Document returns or change the Native error variant. Scoped source_document birth-row transport remains a separate unresolved actual caller boundary. This policy is not a universal new failure rule for other owners. Independent combined assessment remains due. NextQ431.

## Publication target validation timing selected, Q-S961-INT-431

INT selects deferred missing/wrong-kind/nonunique target-invocation validation for the new calls. Complete the actual old writer Result first. Ordinary begin then returns new InvalidValue instead of a session for invalid target metadata. Scoped calls retain actual output extraction, lease drop and source admission before exposing the new target-count error, without returning successful Source. Reached old descendant/origin/admission errors remain first. Preserve their real work/partial effects, not a universal rollback claim. This is separate from Q378's selected declaration-input schedule and Q430's reader Pending.

The live target, real route, original same-reader birth/package/frame/COW relation and actual single invocation remain distinct proofs. The enum itself grants none. Empty ordinary finish moves the first real allocation, nonempty finish uses the same retained work, and Drop installs nothing. Native conservative-first scoped protocol remains on the same actual operation, while independent external calls pay for their own emissions. No extra input, ledger, Field allowance, reserve waiver, parser pass or model snapshot is selected. Full scoped birth, detached/deeper/related/cache/repeated/moved coverage, URI/output/metadata storage and actual two-pass funding remain open. Root adopts each INT recommendation under the standing ruling. No source implementation or formal status change. NextQ432.


## Public provider metadata boundary selected, Q-S961-INT-432

INT selects the narrow new public compose/rewrite/recipe call boundary from F333 current-consumer CONTRACT.md:6 for F-X333/F-X353. Each actual lower public root completes all reachable old lower guards, Source/map/range/sticky/admission/work and I/O Results first. Its new metadata failure may then precede unvisited later Native close/repeat/finish, crop/source replacement, dependency/import/callback/format/publication work, as enumerated in that contract. Preserve all old-versus-old ordering. This is an explicit new-call boundary, not a hidden cross-crate join, universal whole-Native-old-error promise or automatic extension of the registry-getter exception.

No Source/Pending carrier, retry, second writer/decoder, extra operation or new allowance is selected. G4 qualifying failure commits no new grant/debit/input/emitted transaction deltas. Its separately selected pending old-only route preserves actual reached old spend, and prior genuine materializations retain their disposition. Actual new payload-free metadata Io errors are not converted to the historical named normalized-work refusal. Exact old lower priority and current actual caller duties need independent combined assessment before consumer approval. NextQ433.

## Typed note-loader metadata receiver selected, Q-S961-INT-433

INT selects source_notes_with_producer_metadata for the actual Native loader ND30314, which otherwise catches every source_notes Err into Default after its existing zero-text check. Preserve the complete old source_notes Result in an outer Result. Return the SAME actual old successful CT_Footnotes together with a separate inner Result carrying ONLY new producer metadata after old success. Outer old Err follows the exact old zero-text-check/Default path. New metadata is never inferred from a shared Io kind/string or an allocated private marker.

This is an explicit sixth additive lower public callable beyond Q425's five, with no new public type/frame/token/failure enum or binding. Reconcile its F353/HLD03/04/10/14 and actual three-host SemVer/F321 inventory. The old source_notes adapter retains its chosen public-root finalization. Both methods share one actual old parse/registration/install body, never another reader/model/preparer. Existing F353 nine-file provider scope and F333 Native document/field/template scope remain sufficient prospective locations, with all concrete private constructors/borrows still to qualify.

The actual Native outer-success path installs the real returned notes, stages inner failure with its actual call owner and withholds successful new producer-qualified bindings on Pending. A Native-private optional output borrow on the real ScopedDocumentRead carries THIS loader's completion/source/package and metadata scalar to its immediate fragment caller. No graph snapshot, latest-read lookup or post-hoc token is selected. Other constructors pass None. Native locator/reference metadata stays in the actual complete Native owner until after old fallible work and before commit, with both old outcomes observed. No metadata failure becomes empty-note success, Unknown, resource_refused or a hidden G/B grant.

Required literal F333 A1-A21 render/count/formatter/reference/depth/atomicity obligations remain. Old per-part-pool A1-A4 implementation assertions become real per-key producer/demand cases, with no arbitrary extra-byte permission. Conditional required note/endnote/import/inside-image producer coverage stays hard. Consumer approval waits for approved provider contract, claim waits for actual completed providers including F362 LOCAL, and no F353-to-completed-F333 cycle is added. Root adopts both INT recommendations under the standing ruling, subject to independent combined assessment and exact canonical-plan reconciliation. No implementation or formal status change. NextQ434.


## Native metadata result mapping selected, Q-S961-INT-434

INT selects the concrete F333 complete-Native-owner metadata mapping. Actual Native locator/reference Allocation/Size and the ONLY-new metadata inner channel of source_notes_with_producer_metadata feed a private Native Allocation/Size scalar, with Size dominance within that actual joined Native owner. After the old complete Native Result succeeds and before commit, expose it as Native Error::Oxml wrapping payload-free lower OxmlError::Io(OutOfMemory/InvalidData). Preserve old Native Err and selected public-provider Q432 error boundaries. No new public error variant or allocation-backed marker is added.

Only the new typed inner channel may use its contracted two-kind mapping. No old outer/ordinary I/O error is classified by kind/string. Preserve a persistent incomplete status after moving/merging the scalar so an already delivered failure cannot accidentally qualify a note binding. A public lower Err under Q432 is not converted into this deferred joined scalar or retried. No universal Size precedence across independent owners or hidden Source/Pending carrier is selected. Root adopts this exact error mapping under the standing ruling, subject to independent canonical-plan assessment. No implementation or formal status change. NextQ435.


## Scoped birth transport selected, Q-S961-INT-435

INT selects F355 seventh additive lower method source_document_with_paragraph_source_roots from scoped-birth-plan-consolidation packet12682edf. Its actual source_document core returns the SAME CT_Document and separate row-only inner Result, with actual successful direct/table producers and original BodyContent Arc construction. Retain the same two public types and no combined F362 API. Carry the actual private matched fragment/package/main Source pair through document.rs54091/54120 and field.rs5864. Byte equality is integrity only, never correspondence authority. Native field.rs is the ninth affected existing file beyond Q429 eight. This is bounded contract selection, not implemented API or funding/current/source qualification. Independent combined assessment remains due. NextQ436.

## Scoped metadata priority selected, Q-S961-INT-436

INT extends Q430 row-only Pending through complete old Native scoped opening. Lower old failures and actual F353 ProducerMetadata failure remain outer at the selected lower public root, which may precede unvisited later Native work. Row-only metadata is exposed through existing Error::Oxml only after complete old Native success, with old later Native Err first. No double-inner producer Result, error-kind classifier, retry, hidden continuation or universal whole-Native-old-priority claim is selected. Main loader uses ?, distinct from F333 note catch-all, so Q433 remains note-specific. Preserve F353 owner/Size ordering separately and actual old effects. Root adopts these INT recommendations under the standing ruling, subject to independent canonical contract assessment. No implementation, formal approval or feature status change. NextQ437.


## Finite PAGE early-read boundary selected, Q-S961-INT-437

INT selects one same-operation joint read after actual initial model/Field resource preflight, operation, first whole inventory and existing callback-location work. Preserve those reached earlier errors. Only later actual preparation, bundle and raw-discovery invocations may be preempted by that new lower-root Result, with exact old-within-root priority and reached effects. No frozen fallback, retry, factory warmup or allowance change. Independent continuity pass1 accepts the substantive direction and identifies only Q441 metadata correction. No source or formal approval.

## Finite PAGE preservation surface selected, Q-S961-INT-438

INT selects proposed ScopedDocumentReadIdentity and ScopedFieldReadPreservation plus the exact joint reader, current-installation checker and preparation-with-preservation signatures. They remain unavailable canonical APIs. Require actual lower no-rewrite and actual Native no-slot-install under unique owned custody, default gateway invalidation and main package/Source/frame/installation checks after second whole inventory and at raw selection. Changed=false and pointer/byte equality are not certificates. Role/input/copy funding and the missing exact terminal callable remain hard draft gates. No formal implementation or qualification claim.

## Contextual Ruby closure selected, Q-S961-INT-439 and Q-S961-INT-440

INT selects Q439 exact doc-hidden shared resolve_run_properties_with_outer five-argument export in the existing public style_resolver module, preserving the seven-argument complete_ruby_properties API with effective outer context. The real recursive layout and Native nested traversal share that substantive resolver. INT selects Q440 one lazy deterministic completion manager per pass, separate caller-tier painting/FontIds, and exact actual visible/hidden/empty primary-context fallback. The independent B2 contract pass1 is zero defects, smells and nitpicks. Current hps_raise still needs coherent signed migration and actual B2 reset/default/geometry qualification. No source/API availability, formal approval or B2/fullB1-B4 acceptance is inferred.

## Governing HLD work-list reconciliation, Q-S961-INT-441

INT registers the actual F362 continuity pass1 D1 at APPEND.md109 and AFTER.md107/111. Its promised HLD14 update was omitted from the machine-consumed impact list. Root additionally finds the same omission pattern in F355 plan115/117: only04 was listed while its selected scoped appendix requires03/04/10/14. Adopt exact governing lists, preserving the product algorithms. Reconcile F362 risk text with its selected public types/methods and explicit new error boundary, rather than retaining the old no-public-API statement. Root fixes the normal metadata phase separately from the ended audits. Independent finite correction assessment pending. No product source, runtime, formal feature status or full-gate credit. NextQ442.


## Main-only discovery result boundary selected, Q-S961-INT-442

INT selects the explicit NEW discovery-only boundary for the narrowly qualified main-only scalar/current-read class from terminal packet96c3705f. Preserve reached actual shared model/read/Field/namespace-plan and Source/map/exclusion/sticky/discovery semantic checks and actual performed work. The conservative first direction retains the entire existing empty-replacement discovery walker and its actual final bytes/map copy, observes producer Pending before dropping those unused outputs, and returns logical empty discovery without requesting model emission or an outward discovery Source. Unexecuted output-dependent writer Results/debits are not promised. No imaginary reserve, cancellation/refund, subsidy, renewed input or extra factory/read/warmup. Exact writer-only semantic preflight extraction, current namespace plan and role/copy qualification remain hard source stops, no hard202/factory0/Ok0 achieved. Exact fourth callable awaits Q443 correction and independent assessment.

## Terminal preservation-token lifetime conflict, Q-S961-INT-443

INT registers a concrete prospective callability conflict in F362 terminal CALLABLES.md14, which borrows ScopedFieldReadPreservation at the later raw-discovery frontier. The selected sole plan722 consumes that outcome only at the synchronous visited preparation owner, joins it with actual Native no-slot-install and carries owned custody onward, with no reusable/Clone token. The later borrowed token is therefore unavailable under the selected contract. Adopt minimal correction without new attachable authority: preserve the synchronous handback and actual Native owned continuity, then use independently real current lower document/Source/read-class/semantic checks at the later call if sufficient. If not sufficient, return an exact explicit contract choice before source, rather than extending lifetime silently. Original packet stays immutable, author separate correction then independent assessment required. No implementation/formal status change. NextQ444.


## Shared Ruby selected-owner topology selected, Q-S961-INT-444

INT selects the exact B4 two-method CT_P coordination direction, effectful prepare_ruby_property_target on the detached actual graph and ready-only set_prepared_ruby_properties using one lower-private physical selector. Preserve both Simple/Complex/noncontiguous/current/accepted/nested owner domains, actual raw-rPr context and lower lexical-only no-font candidate bool. Higher Native/standalone Field atomicity belongs to detached candidates, low-level reached preparation effects remain explicit. Fresh owned runs move into/out of a temporary existing CT_P solely for staging with actual destination context, no Source/admission/writer or cloned runs. Two additional coordination methods plus the three lifecycle methods and two B2 functions total seven B2/B4 callables, not the entire model inventory. No source/API availability or representative qualification.

## Ruby governing HLD-list correction, Q-S961-INT-445

INT registers F358 B4 contract pass1 D1 at CONTRACT.md57, AMENDMENT.md53 and sole plan596. The exact append promised HLD03/04/08/10/14 but left the consumed list with04/08/10 only. Root adds03/14 to the actual section in a normal remediation phase while adopting the exact reviewed substantive appendix. Finite independent correction assessment remains required. No product behavior, source, runtime, formal feature status or full acceptance changes. NextQ446.


## Shared Field display policy selected, Q-S961-INT-446

Root selects reuse of F349 approved concrete emitter.rs prepare_field_display(&Field) -> Option<Field> and its actual current owner/accepted projection and effective semantic fallback policy. This replaces the named unresolved Field-contained Ruby route with an exact provider direction, not an implemented helper or a new public Field getter. A valid admitted typed Ruby required by F345 must use the actual prepared typed path. Invalid/unpreparable low-level states and authoritative scalar-only overrides retain the exact F349 fallback without claiming typed annotation coverage. No new normalization/selection algorithm, error channel, parser, writer or Source authority is selected.

Add F349 as an actual formal prerequisite alongside F337/F358. Its contract is approved, implementation completion still precedes F345 claim. Exact shared ordinary/code/reference request factoring, projection costs and required valid-state composition need separate consumer reconciliation and independent assessment before approval. F358 remains draft. Root updates the actual plan header, HLD14 dependency and governing impact list now, preserving notation, every A1-A8 and formal status.

## Copied prose correction, Q-S961-INT-447

Root registers the actual prose-check failures at this plan167 and195 from the copied reconciliation. Replace only the two prose semicolons with full stops. Earlier immutable packets and ended reviews remain their actual source. This is punctuation-only correction with no product or algorithm change. The aggregate shell command ended0 because its final adapter check passed, while prose_check reported two violations. Do not treat that aggregate exit as a prose pass. Run prose_check separately after this correction and preserve its actual terminal. NextQ448.


## Terminal review authorship attribution, Q-S961-INT-448

INT registers the provenance nit at q443-terminal-contract-pass1 line7. Original terminal96c3705f and correction74c64dc6 were authored by actual agent /root/field_text_review through the recorded delegated author tasks. The review incorrectly says Model authored them. Model authored the separate F362 continuity proposal, not these terminal packets. Ruby remains independent under either attribution, so no substantive verdict changes. Preserve the ended report and obtain a finite attribution correction, without a confirmation algorithm pass or impersonated review. NextQ449.

## Physical Ruby source prerequisite scope, Q-S961-INT-449

INT selects B1 single-physical-owner reconciliation in the already resumed F358 private prototype before the full B4 source continuation. Actual stopped-before-code packet0a077b62 authenticates all5567 unchanged inputs and documents the live CT_P.rubies/base-range writer alongside inline Ruby. This is the known B1 prerequisite, not a newly claimed shipped regression. Remove transitional side-vector/base-range ownership according to the selected model contract and reconcile its actual existing producers/consumers. Do not fabricate an inline alias or count two owners. Legacy fixture construction/access code may migrate mechanically with an exact mapping, preserving every promised semantic assertion/refusal/source/resource condition and recording intentional placement deltas. No hash baseline re-record, blanket expected-result change, new API beyond the selected contract or SourceReady follows. This is bounded private feasibility preparation, no formal feature claim or canonical product change. Source assessment and Root execution selection precede live overlay/Cargo. NextQ450.


## Related-range provider epoch correction, Q-S961-INT-450

INT registers F336 current-contract-pass1 N1 at plan28. The old readiness paragraph called historical rejected F333revision4 current and treated completed F360 operand repair as future work. Adopt current restored F333e2fe78d8 draft/independent0, F360 genuine LOCAL completion and actual F353/F362 selected-but-unapproved contracts. Preserve all historical refusals/masks and mandatory same-part/own-Field/source/callback/reference/funding obligations. Root corrected metadata separately from the ended audit, with finite independent pass2 required. No feature status, API, product, runtime or approval change. NextQ451.


## Typed Ruby scalar-retirement fixture migration, Q-S961-INT-451

INT selects the specific B1 historical typed deletion/Ruby namespace-test migration at sealed Before text49890-49955. Its old direct-paragraph typed retention assertion conflicts with the selected run-owned whole-Ruby scalar-retirement rule. Use a valid run-owned complete-explicit typed fixture, assert initial owner1, then scalar NEW retires typed owner to0 and its owned producerOnly metadata. Preserve original Source owner/pair, NEW, deletion bytes/id40/authorPrior. Retain a meaningful pre-override changed-default namespace oracle so retirement does not make that coverage empty. The preceding true legacy direct-paragraph Ruby-only opaque literal and raw/namespace retention assertions remain unchanged. This is an explicit intended model/retirement oracle correction, not a silent expected-result change or semantic RED on invalid setup.

## Disposal owner-container accounting, Q-S961-INT-452

INT selects exact disposal fixture structural visits5->6 while Field visits remain64 at sealed Before ruby1167. Moving the separate side-vector owner into its required real containing Run adds one actual run. Preserve the two distinct physical placements and four real Field branches, no opportunistic merge to retain5. Record the exact before/after graph and actual traversal. No quota/budget adjustment, refused-operation waiver, refund, baseline49 re-record or claimed measured performance follows. Both Q451/Q452 are bounded existing-prototype qualification dispositions under Q449, not formal source approval. NextQ453.


## Ruby HTML child formatting repair, Q-S961-INT-453

INT registers B1 single-owner source-pass1 D1 at prepared emitter.rs317/325/347/429. Dispatching Ruby after outer run semantic tags means explicit child bold=false or italic=false cannot cancel enclosing strong/em. Adopt structural Ruby dispatch before ordinary run wrappers, using the existing Field separation and actual inherited-property policy. Preserve mixed ordinary/Field/Ruby content order and all non-Ruby behavior, with inherited-true and explicit-false base/annotation controls. Original50-member source snapshot and ended nonzero review remain immutable. Author normalremediation then independentpass2 before application or qualification. No actual runtime failure or GREEN is claimed.


## Normalization-local effect and prior freshness, Q-S961-INT-454

INT selects the precise normalization-local meaning of ScopedFieldReadPreservation. Some certifies that THIS real preparation normalization did not replace or write the selected current Field's semantic/source/cache/flag/pending/child/ordered state. It does not independently certify equality to the initial read or absence of earlier direct public edits. The descriptor must still be constructor-born, bound to the genuine parsed FieldSource and actual current installation, not an arbitrary value/memory comparison. Observe the actual existing no-write branch, never infer the effect from equality or changed=false.

Prior edit invalidation belongs to actual continuously owned Native custody, established before the preparation call and retained only by the synchronous Some plus actual no-slot-install join. An existing public cache/dirty/lock/instruction edit that leaves the finite storage/source class eligible may still receive Some if THIS normalization truly writes nothing. Such Some neither repairs lost Native custody nor qualifies original values. Tests must retain changed current values and distinguish the effect from freshness, not falsely require None solely because no historical edit marker exists. Stale read installation, unsupported current class or actual normalization replacement yields no effect, with the original old Result/error/work order retained first. Normalize=false yields no effect.

Q443's later terminal still independently requires its actual original/current instruction/cache/flags/legacy and Source/model/namespace semantic preflight, alongside Native history/custody. This choice does not weaken those terminal guards or introduce a prepared-history flag, snapshot, equality certificate, mutation counter, receipt, role, input or grant. Some alone or combined only with installation currency never establishes SAMEreaderArc, Native semantic currency, funding or shortcut eligibility. Source implementation must show the full conjunction.

Root selects this refinement from the exact stopped-before-code packet9957b6a3 and its citation supplement04e0535f. It resolves the source-observation meaning, not an implemented API or completed Source/funding proof. Independent finite contract assessment precedes further source execution. NextQ455.


## Q-S961-INT-534, actual frontier equality API

Register the F-X394 current UA/UE contract finding in S96.1. Its CONTRACT.md60 says frontier PartialEq is unavailable, while the exact frozen Native document.rs9006 derives PartialEq and Eq for Fx394RemovalFrontier. The selected complete field-by-field restoration remains valid. Adopt only removal of the false API premise in a separately preserved contract correction. Keep all fixed497/493byte inputs, original decoder errors, exact stages, rollback checks and unchanged UV evidence. No source, runtime or formal completion follows. The independent review must end before normal correction, with a different clean assessment before source preparation.


## Q-S961-INT-535, actual early control-constructor refusal anchors

Register the independent F-X352 acceptance-placement pass1 citation nit in S96.1, with zero defects and smells. CONTRACT.md17 cites content_control.rs2514-2517 for an early constructor None, but those lines finish the signature and initialize the registry. Actual projected construction and property-measurement failures return None at2522 and2536. Adopt only those exact source anchors in a preserved contract revision. Keep the actual fallback, separate Body channel, shared-publication guards, local candidate work and single accepting-root finalizer unchanged. No source, numeric producer, runtime, complete root coverage or formal completion follows. A different clean correction assessment precedes further source selection.


## Q-S961-INT-536, scoped preparation input reads

Register the F-X394 private source author's explicit preparation disclosure in S96.1. A generic predecessor manifest-hashing loop included the build_packet.py helper despite its exclusion from that task. It was not executed, imported or used to generate the candidate. Preserve that failed process boundary honestly. Adopt verification through explicitly permitted ordinary source, literals, JSON, Markdown and diff inputs only. Exclude generator, runner and controller scripts from content reads and hashes. Do not repeat the excluded read or claim a clean complete predecessor-manifest check.

The candidate's independent changed-source assessment must verify its actual literal edits, whole images, inverses, unchanged old tests and UV, and complete source rosters directly, without depending on any helper script. No accepted source, runtime, new executable or formal status follows from the prohibited read. Keep the exception visible in the sealed handoff, with no rewritten history or synthetic qualification.


## Q-S961-INT-537, actual Revision callback input counts

Register the F-X352 routing ledger's incorrect Revision replacement input count. LEDGER.md70 says seven including self, while the actual frozen revision.rs1035 signature has six. The split signature at1088 has five. Adopt those exact counts, retaining the proposed cohesive optional old-work and mandatory accounting-parent direction as a separate callable proof. No input widening, public signature or old-work timing change follows from the factual correction. Preserve the earlier packet and obtain a clean different assessment of its successor.

## Q-S961-INT-538, semantic text before normalization planning

Register the earlier semantic-work gap in the F-X352 routing ledger's normalization-plan row. LEDGER.md33 places acquisition after no-change guards and before attachment validation6791, but text.rs6787 calls accepted_text. That call reaches append_accepted_text17787 and run_wrapper_paragraph17502, whose real synthetic paragraph parser17525 can reach drawing and Body work. The text comparison is not a proven pure guard.

Adopt acquisition before the actual reached semantic text path, after genuinely earlier old guards. Retain the same numeric state even when the eventual plan is None, and close the actual inherited accepted-text/wrapper path and standalone public String-return fallback separately. Do not grant a new per-wrapper owner, discard a refusal with the absent plan, change swallowed old errors into new propagated errors or infer callable source closure. The new early error frontier and no-plan mutation/finalization need exact contract and independent assessment. Preserve the old ledger and all old Result behavior. No source, runtime or formal acceptance follows.


## Q-S961-INT-539, concrete Ruby input storage coverage

Register the independent F-X352 acquisition-interface pass1 defect, with zero smells and nitpicks. Its exact node/tag contract at CONTRACT.md19 and120 omits a concrete paragraph Ruby observation. Actual text.rs17351 owns Ruby values with separate raw payloads at ruby.rs399 and optional property raw payloads at102, plus ruby_text runs390. These are already selected MODEL input storage, not conditional roots. No product or runtime defect is claimed before implementation.

Adopt explicit inline observation under the real paragraph owner, using separate Ruby/raw-property tags and actual ruby-index/raw-index coordinates, then queue each actual ruby_text Run. Retain paragraph-based base-run ownership and exclude scalar base ranges. Do not collide with paragraph extra XML, reuse old depth children as a storage fold, parse Ruby XML or copy models. Preserve the failed proposal and report, then independently assess a literal successor before claiming complete acquisition interfaces. No source lease follows.


## Q-S961-INT-540, isolated type-proof base applicability

Register Root's first private acquisition type-proof setup failure. The old S352 private tree differs from the selected current reference at crates/rdocx-layout/src/table.rs outside the intended lower-module scope. This is an unrelated baseline mismatch, not a new parser or storage-count result. No source author lease, overlay, Cargo or test ran. Preserve the actual mismatch and the frozen ordinary Rust input copies.

Adopt a separately fresh current HEAD source export with explicit approved lower-module before images and its own new target directory. Verify baseline bytes, Git modes and complete input membership before the new test-only composition. Never reuse the old tree's target for a new tree, alter its unrelated source or erase earlier qualified evidence. This setup correction grants no implementation, runtime or formal acceptance.


## Q-S961-INT-541, accepted-text wrapper source anchors

Register the independent accepted-text boundary pass1 citation nit in S96.1, with zero defects and smells in that pass. CONTRACT.md25 and26 label17625 and17628 as post-resource guard and parsed-result match, but the actual frozen text.rs guard is17612-17614 and match is17615-17616. Adopt those exact anchors only. Preserve the actual old guard priority, new candidate-withholding point, scalar policy alternatives and all pending source gates. Keep the failed packet and report unchanged.

## Q-S961-INT-542, removed context registry member

Register Root's separate integration finding in the same accepted-text proposal. CONTRACT.md72 shares parent.resource_registry into a child and84 initializes resource_registryNone, but the selected separate-Body-channel contract explicitly removed that proposed member and initializer transport. The new parent supplies the actual Body accounting owner and actual controls only.

Adopt removal of both phantom field references and their initializer wording. Keep old mapped input, cursor, work and registry failure duties at their actual existing owners. New Body refusal never enters the old Field sink. Do not restore unused context scaffolding or weaken failure propagation to make the proposal compile. This is a proposed-callable defect, not an executed product regression. A preserved successor and different clean assessment must cover both Q541 and Q542 before scalar policy/source selection.


## Q-S961-INT-543, empty glossary Body baseline constructor

Register the first actual isolated acquisition check failure. Rust E0063 at glossary.rs2017 reports missing root_attributes when the current canonical glossary constructor is composed with the approved prototype CT_Body type. The duplicate lib and lib-test messages have one cause. Check exits101, and strict lint, LIB compilation, discovery and bodies remain unrun. No new executable or acquisition result exists. Preserve that failed epoch.

Adopt a separately reviewed minimal baseline companion for the empty docPartBody constructor: initialize the new optional Body metadata as None, retaining actual glossary-wrapper source authority. Do not import unrelated old-tree changes, transplant main-root attributes, add a parser or change the five reviewed cfg(test) acquisition files. The constructor role and exact source delta require independent assessment before a new check. This is a private baseline prerequisite, not a production-provider, formal or full-feature qualification.


## Q-S961-INT-544, glossary baseline explanation

Register the independent Q543 source pass1 documentation nit, with zero defects and smells. Its HND.md3 incorrectly attributes root_attributesNone to the nonempty parser call final argument. That argument is control_facts at actual Body signature13967-13972. The Body return initializes root_attributesNone at14220-14224. Adopt only that explanation correction in a preserved successor. Both whole Rust images and the one-line source delta remain byte-identical. Independent clean correction assessment precedes overlay and new Rust evidence.


## Q-S961-INT-545, test-only Revision helper placement

Register the actual isolated strict-lint failure after check0. Clippy items_after_test_module reports the new cfg(test) helper at revision.rs4604 after the existing test module2521. Compilation, discovery and bodies remain unrun, with no new executable. Adopt relocation of the unchanged new helper before the test module. Preserve every old source and test byte, all other reviewed modules and both failed epochs. Add no lint suppression. A different clean placement assessment precedes new Rust evidence.


## Q-S961-INT-546, prepared-control retained-source fixture premise

Register the first actual semantic-reader fixture failure. Check, strict lint and lower LIB compilation pass, but saved121's body stops in the first fresh-negative setup at text.rs52111 because retained_resource_run_xml does not expose the expected fourth source occurrence. Control content length4 and earlier setup pass. Neither counter interval, public projection nor the edited-positive arm runs. Preserve the exact failed source, executable and epoch.

Adopt source-backed diagnosis of the iterator's actual selection and real source-record producer before a corrected fixture contract. Do not infer a missing private record from this public view alone, weaken the source premise or fabricate private storage. Different assessment precedes any exact test correction. No semantic-reader, Body accounting, provider or full-feature success follows from this failed body.


## Q-S961-INT-547, activation identity citation

Register the independent activation contract pass1 citation nit, with zero defects and smells. CONTRACT.md9 cites the current Arc identity at lower document.rs6170, which is source_bytes. The actual identity field is6167 and its birth is6199. Adopt only6170 to6167 in that sentence, preserving every semantic byte and the original packet. A different successor assessment must reach zero findings before activation policy selection. No source, execution, initializer or formal status change follows.


## Q-S961-INT-548, auxiliary source-read range scope

Register the disclosed auxiliary current-package producer scan range error. Intended ordinary constructor range29915to29946 and accessor range1170to1210 included adjacent out-of-scope optional definitions. No optional callees, execution, external action or product change followed. Adopt withdrawal of this auxiliary scan, with no further source reads or conclusion adoption. Preserve only its incident handover. The wider current-key producer invariant remains explicitly unproved. Future ordinary source tasks must select their exact allowed definitions and exclude adjacent unrelated ranges. Main glossary qualification and already adopted bounded canonical-reader facts remain separate.


## Q-S961-INT-549, shared selector owning metadata lifetime

Register independent selector contract pass1 D1, with zero smells and nitpicks. The proposed relationship choice drops its original resolved String before the caller copies payload bytes, and strict furniture consumes its owned relationship ID before the caller pushes the selected source. Actual old callers retain those owning values through the respective copy and push. Adopt concrete interface and caller ownership changes that preserve both lifetimes and old String evaluation/drop order. Preserve the original packet and obtain a different clean successor assessment. This is distinct from the already open new-forest allocation policy. No product source or formal status changes.


## Q-S961-INT-550, zero-update candidate wording

Register coordinator composition pass1 N1, with zero defects and smells. Its zero-update sentence calls the local candidate unchanged, although earlier scalar preparation and related emission may already have changed it. Adopt only unchanged to uncommitted in that sentence. Preserve the actual owned candidate lifetime, zero-count preparation/commit skip and all algorithm bytes. Preserve the original packet and obtain a different clean successor assessment. No product or formal status change follows.


## Q-S961-INT-551, lower writer factory visibility

Register lower-parent bridge contract pass1 D1, with zero smells and nitpicks. The proposed document-side operation gateway calls module-private CT_Footnotes::to_xml_root without a crate-visible access change. Adopt the narrow pub(crate) factory signature and explicitly crate-visible new comments to_xml_with_parent declaration. Keep one complete old factory body, W14 tail, Result order and one successful-boundary guard. Export no public context or factory and duplicate no algorithm. Preserve the original packet and obtain a different clean successor assessment before API selection or source.


## Q-S961-INT-552, nested-story copier source attribution

Register the author's correction to later-name FACTS75d4972d:60. Its residual clause attributes copy_fragment_part at29458 to the Native document nested-story remapper. The actual29458 occurrence is a Native field test, and the production import copier has different callers. Adopt correcting that exact residual attribution, distinguishing the actual document remapper from import/test copier paths. Preserve the original packet and obtain a different clean assessment of the literal successor and the actual new input facts. No new product defect, source readiness or formal status change is asserted.


## Q-S961-INT-553, standalone initializer error return boundary

Register independent standalone MODEL contract pass1 D1, with zero smells and nitpicks. CONTRACT7aad793e:14-16 proposes a crate-visible initializer returning document-private WordSourceResult, whose WordSourceFailure is also module-private at pinned document.rs:301/320. Sibling text callers therefore have no selected usable return boundary. Adopt the existing crate-usable OxmlError Result return for this dedicated new-only producer, converting its internal Resource failure through the actual From<WordSourceFailure> for OxmlError. Keep private arithmetic and error types private. Any internal Resource mapping remains limited to this known acquisition producer, never arbitrary semantic errors. Preserve the original packet and obtain a different clean successor assessment. No public scalar/error export, copied fold or formal/source advancement.


## Q-S961-INT-554, fragment copier caller corpus

Register independent nested-story facts pass1 D1, with zero smells and nitpicks. FACTS8019c657:7/49 describes the production copier set without limiting its corpus. A real additional comparison.rs:1558 call exists inside compare_with_options at1138, separate from the field-module import calls and tests. Adopt explicitly limiting those counts to the pinned field-module production calls and acknowledging the separate comparison entry without a broader audit or ordinary-update input grant. Preserve the original packet and obtain a different clean correction assessment. The real document remapper has no copier, so Q552 remains a valid separate correction. No product defect, new forest family or formal/source advancement follows.


## Q-S961-INT-555, plan prose gate correction

Register two actual prose-check violations in the latest F-X352 plan notes, at former lines1476 and1482. Adopt replacing the two prose semicolons with full stops and matching sentence capitals. Preserve the captured before/after images and exact inverse, mirror the wording in the existing progress record, rerun the prose gate and obtain a different correction review. This changes no product behavior, contract meaning or formal status.


## Q-S961-INT-556, public alias witness observation phase

Register independent public styles/CommentsEx witness contract pass1 D1, with zero smells and nitpicks. CONTRACTc047a9ee:77 observes the entire nonzero update, but its exact single-read/event predictions at85/87 omit real debug saved-copy preparations and their repeated final-flush hooks. Adopt an explicit primary-preparation observation protocol while retaining every actual debug reader, writer and assertion. Prefer the bounded prefix through the first actual primary CommentsEx read, with source-backed first-phase identification and later visits retained as diagnostics rather than erased or claimed absent. Preserve all public setup, failure-stage rules and observer noninterference. Obtain a different clean successor assessment before any private source exception. No executed witness or product defect is inferred.


## Q-S961-INT-557, superseded Ruby selector wording

Register the stale unresolved-selector assertion in F-X358-design.md at former line424. The later adopted Q444 topology already selects one lower-private physical policy and the two CT_P coordination methods, with a seven-callable B2/B4 subset. Adopt replacing that paragraph with the selected disposition and an explicit reference to Q444, preserving all actual source, borrow, order, cost, representative and full public-inventory gates. This wording correction selects no extra API or implementation and changes no formal status. Obtain a different finite correction assessment.


## Q-S961-INT-558, finite review activity wording

Register one activity-description nit affecting the F355 body-control domain pass1 and F394 masked-relationship component pass1 reports. Each cites inspected ordinary Rust but says no source was accessed or changed. Adopt clarifying that ordinary source was read and no source was changed. Preserve both ended reports and their substantive findings, with a separate explicit correction. This is review provenance wording only, not a product fault or new runtime observation. No formal status or substantive clean-review conclusion changes.


## Q-S961-INT-559, body-control publication row representation

Register the uncovered body-control paragraph representation within F-X355 A5/A6. The selected Direct/TableCell target and fixed table-row tuple do not express its producer-born nested path and whole enclosing-control emission. Adopt the INT recommendation to assess one opaque ParagraphSourceRoot row, one substantive borrowed locate method and one ControlParagraph target variant. This proposed inventory is three public types and eight methods. It is not API availability, full domain closure or implementation approval. Preserve the distinct original-domain/capture/COW/emission and funding gates, and obtain a different finite contract assessment before selecting the exact signatures.


## Q-S961-INT-560, render-entry error cause collision

Register the F333 design assertion at former line159 that a public render-entry catch can identify an actual normalized-work budget cause from an InvalidValue or Io(Other) payload. Native render_template_with_formatter accepts an arbitrary Native Result at document.rs53349, and template.rs1609 propagates that callback Result. Native Error::Oxml and Error::Io are publicly constructible at error.rs6. A callback may therefore return the identical variant and text without a lower budget refusal. Exact message matching at the outer render boundary cannot preserve the promised callback error class. This is a draft-contract defect, not a changed or executed product behavior.

Adopt producer-classified transport at the actual lower operation boundary, with no public-entry message or sticky-state fallback. F353 owns one additive repeat_source_with_work_outcome method and the shared classified copy core. F333 consumes the typed channel. F336 owns its part-qualified related-repeat message. Preserve every original named-refusal acceptance criterion, and keep other actual normalized producers explicit until their own typed boundaries close. Do not silently drop those paths or claim this one repeat method closes all render errors. Obtain a different combined assessment before selecting the exact extension.


## Q-S961-INT-561, new plan prose correction

Register the actual prose gate's six semicolon violations in newly added tracked F336/F346/F353 and shared sprint text. Adopt full-stop punctuation and matching sentence capitals, including the same new sentence in untracked F333 and mirrored progress records. The saved exact replacements change no signature or contract meaning. Preserve code punctuation. Rerun prose and obtain a different finite correction assessment alongside the affected contract review. No product, status or runtime acceptance changes.


## Q-S961-INT-562, form-position capture provider dependency

Register the concrete dependency exposed by F346's first source preparation: actual run capture consumes the inner form events before accepted legacy metadata parsing, and the current transcript has no independent fallible observation result. That preparation changed no source and ran no Cargo. Adopt the independently reviewed F355 read-input capture producer as the shared provider and add F355 to F346's formal dependencies. F355 retains F342 as its prerequisite and has no reverse dependency on F346. Draft feasibility may compose proposed contracts, while F346 approval needs approved provider contracts and claim needs genuine completed provider ancestry. No subset is silently treated as full provider completion.


## Q-S961-INT-563, birth transcript growth

Register independent birth-capture source pass1 S1, with zero defects and nitpicks. The prepared raw_xml.rs reserve_piece at304/318 requests only len+1 when capacity is exhausted. Actual normalized closing-tag gaps can create a linear number of nonmergeable pieces, allowing quadratic cumulative row movement under an exact-capacity moving allocator. This is a source-backed possible cost, not an executed allocator or latency observation. Adopt checked geometric requested growth with the same fallible Pending channel, and preserve the original source packet and ended nonzero review. No Cargo or runtime has occurred.


## Q-S961-INT-564, typed refusal guard lifetime

Register independent typed-repeat source pass1 D1, with zero smells and nitpicks. Prepared text.rs4331 binds the normalized-output guard as a named local and retains it across registry acquisition at4338. The baseline lazy Boolean operands release their temporaries at each operand boundary. The source comment and proof incorrectly claimed the overlap was inherited. This changes lock lifetime for existing resource_refused callers as well as the new typed method. No runtime overlap, concurrent failure or deadlock was executed or claimed.

Adopt releasing the actual output guard into a scalar decision before the registry branch, preserving local/output/registry precedence and the real second writer_error query. The [Rust Reference temporary-scope rules](https://doc.rust-lang.org/reference/destructors.html#temporary-scopes) independently support the operand-boundary distinction. Preserve the ended nonzero report and original packet, correcting its activity/guard attribution only in a separately sealed successor. No public API, error payload or provider eligibility changes.


## Q-S961-INT-565, standalone paragraph admission parity

Register independent F346 parser-observer source pass1 D1, with zero smells and nitpicks. The private coordinator calls broad admit_word_source and returns the first paragraph without the existing standalone-owner validator. Two qualified sibling paragraphs can therefore pass its route while ordinary from_xml_fragment rejects the second root. Source citation: .claude/scratch/F-X346-parser-positions-feasibility-20261122/lower-observer-source/text.prepared.rs:21702, :21725 and :21741, compared with text.before.rs:21229 and :39 through :81. This is a source counterpath, not an executed result.

Adopt the existing substantive validate_word_owner_fragment route after the same reached admission and before typed construction, retaining ordinary standalone error order and actual inherited-context qualification without inserting namespace bytes or inventing a second validator. The author must establish the existing unchecked-owner validator's compatibility with inherited bindings rather than claiming it. Add common genuine multiple-root and trailing-input parity controls, protecting the four prior tests, old assertions and fixed core identity. Preserve the ended nonzero packet and review. Diagnostic and fixed source images must receive a different source assessment before any Cargo. Nested accepted observations, non-run geometry, funding and full B2 remain unqualified. No formal story status or provider completion changes.


## Q-S961-INT-566, root wrapper reborrow invariant

Register the concrete representation gap found during F355 reborrow reduction. The selected root-owning wrapper retains Arc<BodyContent> plus navigation, while the actual mutable traversal returns Option at crates/rdocx/src/document.rs:24163, :24226, :24268 and :24310. Existing unit setters such as paragraph.rs:1356 cannot propagate a new lookup Result. Stable ancestry alone does not eliminate that dynamic branch in safe Rust. No source or runtime failure is claimed.

INT resolves the former absolute no-new-panic-branch design constraint by selecting an explicit checked private representation invariant. A root-owning wrapper may be constructed only after successful exact target selection. It exclusively owns the enclosing mutable root slot, and its methods may reborrow only that selected CT_P or descendants. No wrapper method can replace or reorder its ancestor control/table/row/cell containers. The accessor may assert this private invariant when resolving the stored navigation, with an invariant-violation panic rather than unsafe access, a silent no-op or changed public Result. This does not select input-triggered fallback behavior. All valid supported inputs and safe wrapper operations must preserve the invariant.

This is an explicit internal failure-policy tradeoff, not a claim that the current optional helper is statically infallible. Count the lookup/check work and retain first actual compiler/body failures. Complete source review must audit all constructors,170 method declarations and their mutation/loan/consuming bodies, proving that safe callers cannot reach the invariant violation. A contrary actual path blocks the mechanism and must be repaired at the shared invariant. No unchecked pointer, forced strong snapshot, ordinal-as-source authority or premature successor Weak is selected. Different finite assessment precedes any source preparation.


## Q-S961-INT-567, staging group transport and deferred failure

Register the missing fallible mutable-group transport through clone_for_staging, whose actual signature returns Self at crates/rdocx/src/document.rs:27842. Existing Parsed sharing at:27853 does not copy per-Document current authority. Save still performs actual package I/O at:30748, output writes at:30997, and consuming reopen constructs another Document at:31363 through:31426. An early metadata Err could outrank later old errors, while losing the failed vector prevents per-root discharge. No source or runtime result is claimed.

INT adopts an owned per-Document group collection with checked count/element-width/isize limits, one fallible reserve and fieldwise Weak/scalar/range copying. Preserve current None exactly, add no retained strong model owner and share no mutable links across staged Documents. Do not use an infallible new Vec clone or add a public error return to clone_for_staging. On new Size or Allocation retain its actual first payload-free kind in private pending state, preserving that state through later staging/reopen. Existing ordinary model allocations remain their old behavior. Count group traversal, Weak operations, capacity, simultaneous storage and every staging copy.

Select conservative document-wide failed transport debt once group copying fails. An allocation-free fact records whether an actual selected publication consumer requires the missing transport. Deleting or invalidating one root cannot clear the whole debt without a separately proved complete discharge. No silent successful fallback may satisfy a required positive. Complete replacement/read association needs explicit transport or complete proved retirement, never reinterpretation of indices or automatic clearing during reopen.

Retain every reached old fallible public-root Result and required lease cleanup before exposing that new debt through existing Error::Oxml conversion to payload-free lower Io(OutOfMemory) or Io(InvalidData). Select a needed metadata failure before final live candidate installation or success-value return under Q573. In save this deliberately permits the actual old file write to succeed before the new metadata Err is returned. No rollback or unchanged side-effect guarantee is claimed. Old package, writer, callback, I/O and reopen errors remain first. Prepare-staged-package and intermediate reopen success do not by themselves expose the new failure.

Concrete implementation must inventory internal callers of public serialization helpers before selecting exact private signatures. Internal serialization inside a larger public operation must carry this typed private metadata outcome through the larger old Result, without prematurely flattening it into a public helper Err or reclassifying callback errors by text/variant/sticky state. This is substantive shared producer plumbing, not another public callable. The precise call graph, needed-consumer facts, reset/discharge points and old-error ordering remain approval gates. Q430/Q436 alone did not prove this staging policy. Different finite assessment and actual source qualification remain due.


## Q-S961-INT-568, restart source overlay path

Register Root's concrete custody metadata finding at .claude/scratch/S96.1-restart-20261116-1/SOURCE132-RECONSTRUCTION.json:22. Its core_overlay_packet named a nonexistent core-growth-source/fixed directory. The actual retained complete core image is core-growth-source/raw_xml.fixed.rs. Actual source hashes, saved executables and test results are unaffected.

Adopt an explicit corrected successor SOURCE132-RECONSTRUCTION2.json mapping each of the three actual retained source files to its original product path, byte count and SHA-256. Root verified all three retained images against the fixed overlay identities. Preserve the original mistaken record and sealed lower-run1 packet. The successor supersedes only restart reconstruction metadata, without rerunning unchanged compilation or bodies. A different finite metadata assessment remains due. No formal status or provider claim changes.


## Q-S961-INT-569, exact save source anchor

Register independent staging-group contract pass1 N1, zero defects and smells with one citation nit. The Q567 text cited package save I/O one line late. Actual candidate.package.save(path)? is at crates/rdocx/src/document.rs:30748. Correct that numeric anchor in the sole plan, progress and both shared mirrors. Preserve the ended nonzero review. The output writer anchor30997 is independently verified and remains unchanged.

Adopt this citation-only correction. Selected error priority, save-write-before-metadata-error tradeoff and all unclosed private plumbing/source gates are unchanged. No source, artifact, test result, formal state or provider claim changes. A focused independent successor review must assess the corrected citation before the finite policy is treated as zero-nit.


## Q-S961-INT-570, observation before final group acceptance

Register the actual private diagnostic counterexample. Saved133's exact top-level-decline body fails101 at text.rs32409 after ordinary-model equality, one preserved bookmark and absence of a final typed Field are established. The old observer nevertheless returns a nonempty positive row vector. Its complete call at the diagnostic text.rs16044 precedes the later grouped projection/fallback and actual splice. This is an executed private observation defect, without any claim of a canonical product failure.

Adopt the already independently source-reviewed fixed post-splice publication frontier, shared by top-level and instruction-child batches. A declined group drops only its own positives and never clears global paragraph Pending. Preserve the actual failed streams and saved133. The independent nested control separately demonstrates two actual accepted instruction operands with zero returned rows, while the genuine discarded-child control passes. Those actual outcomes qualify their reached premises only. Fixed execution, wider nested/result-cache/non-Run/funding/B2 and all provider/formal/final gates remain pending.


## Q-S961-INT-571, retirement-policy prose punctuation

Register the actual prose-check finding at .claude/plans/F-X355-design.md:792:99. One new retirement-policy sentence contained a prose semicolon. Replace it with a full stop and capitalize the following word, preserving the mutation/error frontier and all source contracts. The original failed Q570-prose stdout/stderr and exit1 remain retained. This is punctuation-only remediation, without a source, runtime, provider or formal status change.


## Q-S961-INT-572, observation sort allocation channel

Register independent observation-ordering source review D1, with zero smells and nitpicks. The private coordinator's positions.sort_by_key at retained instruction text.fixed.rs21907 can allocate scratch observation storage outside the selected fallible metadata channel after Pending was checked. This is a source/API defect, not an executed allocator failure. Existing semantic parser allocation exceptions do not cover this new disposable metadata sort.

Adopt allocation-free ascending physical-start ordering, using sort_unstable_by_key only after establishing that each returned occurrence has a distinct exact begin-event start, or otherwise retaining any required equal-key order without allocation. Equal decoded names provide no tie authority. Preserve all old/prior tests and their assertions, source packets, failed review and actual18-body instruction run. The [Rust slice sorting documentation](https://doc.rust-lang.org/std/primitive.slice.html#method.sort_unstable_by_key) documents the nonallocating replacement. No numeric peak, allocator-fault or pinned-implementation measurement is inferred.

Authorize one bounded private Tree1 source correction in existing lower text.rs only. The author must seal before/fixed images and literal diff/inverse, source-backed start-uniqueness reasoning and complete current identities, then stop for a different source pass. No new helper, callback, allocator experiment, injected failure, Source/budget/Pending assignment, file/module/trait/feature or quota. Existing physical-order controls already exercise the relevant behavior, so add no implementation-mirroring test. Root may later run only affected check/strict/compilation and observer cases after that source assessment. No allocator RED is claimed or required from a fabricated failure. Wider result-cache/non-Run/funding/B2/provider and formal/final gates remain open.


## Q-S961-INT-573, metadata finalization and live-install contract

Register the governing atomicity ambiguity between the former sole-plan scope/A7/resource row and the newer Q567 deferred metadata/I/O policy. The former clauses at F-X355-design.md32/77/87 did not distinguish historical publication failure from a new metadata error after successful old I/O, and final candidate-install placement remained open. Actual save writes at Native document.rs30748 before its infallible install, and to_bytes writes at30997 before its install. Control/template commits are likewise after their old fallible preparation. No current product/runtime defect is claimed.

Adopt final metadata selection after all reached old fallible work and required lease cleanup, but before final live candidate installation or returning the success value. Old errors remain first. A needed metadata fault does not install the candidate into the live Document. In save, an old successful file write may already have occurred, and actual work/counter/I/O effects remain. This is not universal rollback or an unchanged file guarantee. For an unchanged/no-commit branch, select accumulated needed metadata immediately before its old success return. If no needed fault exists, perform the same old final installation/commit and return.

Reconcile the governing scope, A7 and resource row plus all current Q567 mirrors. This clarifies the previously open infallible-install frontier and supersedes any reading of complete-old-Result wording that would install the live candidate before the new metadata check. It does not move old fallible errors earlier, classify callbacks by payload, discard temporary metadata or change the separately selected opening-observation/outer-producer error boundaries. Exact private typed carry on both old outcomes and actual needed/discharge/caller wiring remain source gates. Different finite contract assessment is required before source preparation.


## Q-S961-INT-574, read-root fixture strict lint

Register actual strict Clippy failure85114, exit101 and one compiler-message. The new mismatch fixture at private Tree3 document.rs15232 uses Box::new(Vec::new()), which violates box_default under the required -D warnings. The ordinary all-target check59425 passed0 with zero messages. This is a test-constructor lint failure, not a runtime result or expected RED.

Adopt the compiler recommendation Box::default() for that one new fixture initializer, preserving its actual empty RawXml value, every assertion and all old test bytes. No lint suppression, provider/API change or new test. Preserve original source/strict failure and seal a separate one-line successor for a different focused source assessment before resuming affected checks/compilation. All five body premises and full provider/final gates remain unexecuted or pending.


## Q-S961-INT-575, internal serializer metadata finalization

Register the concrete design seam in crates/rdocx/src/document.rs:29993. save_as_package_class calls public to_bytes_as before the later write_atomic_file at29994. Finalizing new needed group-copy metadata inside that intermediate public byte method would skip an old reached file error at the larger public root, violating Q573. This is a source-backed design gap for the proposed metadata extension, not an executed current product failure.

Adopt one substantive private byte-production core shared by those two existing public consumers, retaining actual class preparation, buffer writing and byte validation. The private core accepts the same concrete chain-local RootGroupCopyCarry as staging/preparation/package extraction/reopen, records producer state on both old outcomes and never selects a new metadata error itself. Each actual public root performs all its old reached fallible work and required cleanup before selecting its own needed fault and then returning success or installing a live candidate. No string/variant/I/O-kind classifier, TLS, new public callable, generic framework or forward-only wrapper.

For saves_as at document.rs30761, keep independent carries for self and other. Preserve all old comparison, writing, debug agreement and receipt cleanup in their actual order. Only after the complete old success outcome, select the first needed fault in self-then-other evaluation order. Do not OR unrelated Documents' needed facts into another failure cause. Same-Document staging/reopen transports only its own first producer-recorded Size/Allocation state and actual needed fact. A failed or unneeded branch cannot erase prior debt without separately proved complete discharge.

The concrete proposed private state is RootGroupCopyCarry { first: Option<RootGroupCopyFault>, needed: bool }, with scalar Copy Size/Allocation faults. Existing substantive staged_current_output, saved_package, prepare_staged_package_in and reopen cores take a mutable carry. Record candidate state before and after the old body, including Err, and retain the accumulator outside consuming calls. Preserve old Result types and actual short circuits. The full progress proposal names the existing private signatures and consumed-candidate boundaries. Lower row Pending and F353 outer metadata retain separate creation owners and typed boundaries. This is bounded contract selection for independent assessment, with no source lease, full caller/catch/reset/discharge audit, allocator/runtime or provider readiness claim.


## Q-S961-INT-576, prior reader subset exclusion versus control coverage

Register the concrete source-contract conflict at retained lint-source/document.fixed.rs15349 through15361. The fifth qualified reader control contains both a synthetic empty table-cell paragraph and a real declared top-level control with an empty paragraph, yet requires all rows to be empty. That was the first Direct/TableCell subset exclusion. Preserving it byte exactly contradicts the next required body-control positive. This is a source-backed contract conflict, not an executed new product failure or a proven RawXml fallback.

The bounded current source trace reaches Body/sdt constructor classification at canonical document4181 through4188, sdtContent4245 and owned p4251. Control optional properties/content parse at content_control2632 through2648 leads via Empty p dispatch3800 through3814 to from_empty_root3271 and actual SdtContent::Paragraph push3283. Empty CT_P construction at text18374 through18379 succeeds for the attribute-free paragraph. Complete control end2668 and raw Some2578 return to actual body ContentControl insertion in retained document14230. Those static facts support a genuine proposed positive without broadening semantic admission. The old executed control asserts only exclusion, not a typed-model or RawXml premise.

Adopt a narrow explicit exception to the source-task preservation requirement. Keep the original combined XML fixture bytes, ordinary/observed model parity and all unaffected assertions. Replace only its obsolete all-roots-empty assertion with exactly one actual control paragraph row and explicit zero synthetic empty-cell rows. Establish actual final typed control and paragraph first, then exact enclosing body slot/Weak, producer path, empty-paragraph envelope and borrowed lookup. The same stronger successor control belongs in diagnostic and fixed images. A diagnostic zero-versus-one failure counts only after its real typed ownership premises are reached. Rename the control to describe the extended contract if needed, retaining the old image/runtime packet unchanged.

The other four reader bodies and every preexisting canonical assertion remain byte exact. New direct/nested control and actual None/raw fallback controls remain required. This supersedes only the blanket protection wording for that one subset-exclusion expectation. It does not loosen old model/error/fallback behavior, invent source rows, change input, alter unsupported domains or claim a runtime result. Obtain a different focused contract assessment before the source author changes this test or resumes product edits.


## Q-S961-INT-577, exact internal class-serializer anchors

Register the concrete citation error in the Q575 opening sentence at F-X355-design.md931 and its current mirrors. The actual public class-byte call is crates/rdocx/src/document.rs29993 and the following write_atomic_file begins29994. The former references29994/29995 were each one line late. Adopt literal correction of those two anchors only in the four current Q575 mirrors, retaining the already selected intermediate-call error frontier and all source/runtime results. Historical review and checkpoints remain evidence of their original statements, with this explicit correction. No product, API, failure policy, source lease or formal status changes. A different focused citation assessment follows, without repeating the clean broader carry contract.


## Q-S961-INT-578, composition admission error conversion

Register actual all-target check98069 exit101 on private prepared document63cb3bf0 at document.rs7367. Two E0277 emissions, for lib and lib-test, report that SourceCopyFailure has no From<WordSourceFailure>. Two failure-note compiler messages are also retained. No strict, LIB compilation or body ran. This is a compiler failure, not intended runtime RED. The original four-test source packet, clean static review and complete failed streams remain immutable.

The old untyped compose question mark used the existing From<WordSourceFailure> for OxmlError at private document312. That conversion extracts the actual Input or Resource OxmlError payload unchanged. The new private return type cannot implicitly chain that conversion with its existing From<OxmlError> for SourceCopyFailure. Adopt a local explicit map_err(OxmlError::from) at that same admission call, followed by the existing question mark into Other. Preserve admission's old location/error payload and its ordinary category, with no message classifier or new broad From implementation.

Authorize only this bounded existing Tree2 document correction by the assigned author. Whole text7bde447b and all767 prior plus four new controls/assertions stay byte exact. No new test, API, provider, helper, admission/policy/metadata change or lint suppression. Seal a focused before/fixed image, exact diff/inverse and updated extraction proof, then end for a different source assessment before rerunning affected checks. The earlier two-replacement extraction proof remains historical. This successor adds the explicit same-payload conversion, without a new execution or provider/final readiness claim.


## Q-S961-INT-579, instruction-node review source anchors

Register the concrete source-citation mismatch at .claude/reviews/F-X346-instruction-result-node-contract-pass-1.md19. That report names immutable nontransfer text e0445e50 but locates its actual group splice at16890 and node publication16895. Actual runs.splice is16877, followed by the node publication loop. The cited16890 is property splicing and16895 is a closing brace. Its line15 also points the Debug derive to a blank source line. These are review citation errors, not a product/runtime defect or a reason to repeat unaffected tests.

Adopt a focused successor from the actual different contract reviewer, checking every source anchor against the named e0445e50 image and preserving the original ended report unchanged. The owning-handle/result-slot-prefix proposal is not changed by this factual correction. No source lease follows until Root consumes the accurate focused successor. Keep source/code proofs, actual23 passes and broader domain/funding/provider/final gates unchanged.


## Q-S961-INT-580, control observer terminal reborrow lint

Register actual strict all-target Clippy65046 exit101 on fixed controlb921cf4d at content_control.rs3339. The needless_option_as_deref diagnostic is emitted for lib and lib-test. Fixed ordinary all-target check71385 passed0 with zero compiler messages. Diagnostic saved142 already supplies three intended missing-row REDs and one passing raw-fallback/old-error control, but no fixed LIB/body ran. This strict failure is not runtime RED. Preserve its complete original streams/source/static review.

Adopt the compiler's local terminal-use correction, matching the existing paragraphs Option directly in that Empty-paragraph observation arm instead of paragraphs.as_deref_mut(). The Option contains only a mutable reference, so this moves that final reference without moving or dropping the owned observer/context. Preserve the actual paragraph insertion, needed flag and observation call, all other reborrows, old Result/Some/None order and input geometry. No suppression, helper, API, admission or new test.

Authorize only the exact existing private Tree3 content_control source correction. All eight reader controls and every old assertion remain byte exact, other three source files/core remain unchanged. Seal focused before/fixed/diff/inverse/protection and updated exact source identities, then END for a different source review before corrected checks/strict/LIB. This is bounded lint remediation with no runtime/provider/funding/formal claim.


## Q-S961-INT-581, current-raw walk extraction anchors

Register N1 at .claude/reviews/F-X358-current-raw-walk-integration-contract-pass-1.md. The concrete current-raw extraction proposal named T34158, a closing brace in the Started-event arm of retained text11b6a37f. Actual Reader construction is T34147 and the substantive root loop beginsT34150. Adopt literal correction in sole F358plan and current progress mirror, leaving the factored algorithm, prospective callsites, old-error ordering, numerical policy and source/runtime identities unchanged. Historical ended review remains intact. This is a citation nit, not product or runtime failure. A different focused pass must confirm the correction before treating this bounded contract as zero findings. No sourcelease, formal status or provider/final gate change.


## Q-S961-INT-582, direct-Ruby metadata inventory failure owner

Register the concrete producer-to-consumer design gap exposed by actual retained T4811 template_revision_read_context: it discards the returned normalized output while keeping the lease, whose DropT3510 restores previouscapture. A new metadata fault stored only on that discarded output would be lost. Failed row/registration reserve also cannot reliably retain an unbounded list of failed individualRuby identities. One firstcause plus a differentRubyneededbit would misassociate fault relevance. This is ordinary source-backed contract analysis, not an executed allocation-failure result.

Adopt INT's recommendation from Ruby's normal author handback: the actual read-backed emission root consumes one COMPLETE direct-Ruby inventory. Firstnewmetadatafault belongs to that rootinventory and is selected after its complete oldsuccess, with no per-Rubyneededbool. This explicitly can refuse an otherwise successful read-backed emission even when its old rootcache path skipped an individualRubywriter. It is a new bounded conservative failure policy, not implied by per-occurrence matching or a general Source grant. Root adopts under standing user direction without another permission round. Nested-context typedhandback and actualinventoryproducer/sourceimplementation remain gates before source selection.

Propose private ReturnedRubyInputs with actualborrowedmodel/borndescriptor/maprows and first Option<DirectRubyMetadataFailure>, whose explicitcreation variants are Size,Allocation,Correspondence(OxmlError). Populate only from actualcheckedwidth/reserve/newmatching producers, never classify arbitraryoldInvalidValue/I/Oerrors. Existing returned_run_inputsD5960 gains the seventh mutableoutput and returned_block_inputsD6109 the fourth, passed through recursion so no second childVec/fallibleappend. Newfirstfault stops only newmetadata growth, preservesitscause and continues everyoldtext/raw/path/childvalidation Result unchanged. The old Fieldregistry remains separate.

Existing template_read_source_outputT4762 takes that privateinventory as an additionalborrowedoperand, keeping oldcontext/text/rawvalidation in their actualorder, then checkednewregistrations in actualTemplateWordCapture. DirectRubyRegistration holds actualaddress/borndescriptor/map/consumedbit, no modelborrow or newWeakauthority. Newregistration/lookup/correspondence failure cannot license unprovedunchangedreplay or return early ahead ofoldchildwriters. Actualregistrationconsumption remains on the realwork/emission context. Existing infallibleinto_word_partsT4033 and resource_refusedclassificationwriter_errorT5235 are not newmetadatafailure outlets. SourceCopyFailure is not present in these retainedR/T/D images and supplies no usable classifier here.

Each offiveread-backedcallersD7385/7449/7676/8267/8338 owns itsinventory outside an oldResultclosure. Preserve membership/model checks, allcollectors/Fieldregistration/contextcreation, actualdocument/item/comment/note writer, outputextraction, leaserestoration and allremaining oldw14/admission/constructor work. Capture newmetadata state separately on BOTHoldoutcomes before restoring/droppingactualcapture, never return fromDrop. Afterclosure finishes return oldErr first, else thisrootinventoryfault, else the actualcompletedSource. WholeDocument includesdeclare_source_w14_on_root andfinaladmitD7400-7410, BodyItem includesadmitD7455, comments/notes retaintheirrealw14/admitorder. No earlyselection inT4762/childRuby/into_word_parts.

T4811revisioncontext needs explicittypedhandback at its actualwriter/preparercaller on botholdoutcomes and sharedactualregistrationconsumption through inheritedcontext, never clonedconsumedbits/Dropfinalization. Existing cachedRubyfirst_mapping_error/check_mappingT28040-28090 is only sameframe precedent, not permission to merge distinctrootfault into Fieldcause or select beforelater siblings. FutureNative liveinstall roots retainthisownfault throughlater oldvalidation/reopen/cleanup to onecommit, not prematurepublichelper finalization. Exactnested/allcallerhandbacks andstandalonewithoutobservedfacts remain realSTOPs. No sourcelease/publicAPI/XMLparserorwriterduplication/F355carryreuse/funding/B3/provider/formal/finalclaim. Different finite assessment follows this selected policy and proposed transport.


## Q-S961-INT-583, direct-Ruby inventory method anchors

Register N1 from different direct-Ruby inventory-fault contract pass1. Q582's Drop3506 and into_word_parts4021 references pointed to their ownerstruct declarations. Actual Dropimpl startsT3510 and its restoration3512, while actual into_word_parts method startsT4033. Adopt literal method-anchor corrections in soleF358plan/progress and both current sharedQ582mirrors, preserving the actual rootinventorypolicy, olderrorpriority, source/runtime and historicalreview. Q583-CITATION-EDITS retains four exactforward/inverse correctionepochs. This is citationprecision only, not a product/runtimefinding or sourcelease. A focused different successor confirms zero remainingfindings before boundedcontractadoption.


## Q-S961-INT-584, run-owned Ruby admission fixture migration

Register eight actual existing-test failures from signedfixed saved151, plus a fourteen-control admission audit for the same owner premise. Actuallowercheck/strict/LIB passed0. Three new signedcontrols and44of52selectedbodiespass, but eightoldadmissionbodiesfail. Preserve allstreams/actualassertions, no GREEN or B3acceptance. Exactsameeight on freshlyhashed saved99unsignedbaseline also allfail101 at the same assertionlines/payloads, so these are pre-existing privateprototype qualification failures, not demonstrated signedmigration regressions. The saved99earlier23selectedpasses neverqualified these eight. NewdiagnosticsignedSomeRED and2passingcontrolsremainseparate.

SourceD23265-23270 and23299-23315 show actualdocumentfixtures stillusing p/ruby instead of selectedp/r/ruby. Other document/control fixtures in the fourteen-control audit repeat that obsolete paragraph/direct-control placement, includingunchangednegative-2/BADD23545. The run-owned prototype's actual RunChildAction::Ruby owns the admitted typedconstructor. Direct paragraph Ruby is now opaque. Thus oldouterdocumentcount/resource/no-error assertions canfail orpassvacuously without reachingtheirintendedRubyconstructor. Standalone CT_Ruby::from_raw checksstillgenuine butcannotqualifywrongouterowner.

Adopt INTrecommendation: migrate only these actualtestcontexts to realrun-owned Ruby and its matching control/paragraph wrappers, retaining everyRuby payloadbyte/namespace/property/unit/BAD/negative-2/inputsize/resourcefixture/earlier-error substitution and every substantive oldNone/error/raw-preservation obligation. No -2toinvalid substitution, weakeradmission/domain, expectederrorwaiver or budget/injection. Newouterrun adds a realconstructor, so preserve expected INNERconstructorcounts with explicitgenuineouterbaseline accounting rather thanblindlyrepinningnumbers. Qualify actualouterrun andactualtyped-or-RawRuby outcome before descendant/count claims. Keep directCT_Ruby existingcountsunchanged. Zero cases must first reach the intended constructor, not relyonopaque paragraphpassthrough.

Exact neededwrapper/count/testexception edits require normal authortrace and differentcontractassessment before source. Any newly reached outercapture/resource/constructor firstfailure remains its actualstage and must be preserved, notfixed by shrinkingheavyfixtures or changingbudgets. Ifordinaryproductbehaviorcontradicts its selectedoldResult/error contract, registeraseparatefinding andfollowproductlifecycle, notdisguiseitastestmigration. Allnonaffectedoldassertions andsigned-sourcefirstfailureepochremainimmutable. No sourcelease, runtimepass/provider/funding/formal/finalclaimfollowsregistration.


## Q-S961-INT-585, Ruby constructor qualifier owner dispatch

Register the separate production-source dispatch mismatch in retained D4145/D4359/D4389-4403 versus actual RunChildAction::Ruby parsing at T11971-11997. The constructor qualifier still selects Ruby as a directparagraphchild, but actualrun-child dispatch has noRubyarm andfallsOpaque. ActualnaturalrunparserconstructsRuby. This is source-backed privateprototype behavior, distinct from Q584's stalefixtures and from signedRaise type migration. No new executed arbitrary-input result is claimed.

Adopt INTrecommendation to reconcile the existing substantive qualifier with the actualselected run-owned producer: remove paragraph-direct Ruby constructor classification and select Ruby at the genuine qualified nonempty Run-child branch in the same walker, preserving actual empty/raw/foreign disposition and standalone rootRuby qualification. Reuse existing Ruby constructor/scalar/prefix/Started-capture/None/resource/error handling, never add a seconddecoder, test-onlyadmission route, fakeSource/allowance or broadopaque waiver. Exactsourcecaller/context/error/workproof needs differentcontractassessment before source.

Coordinate with Q584: the corrected author trace locates18stale wrapper sites across all14auditedtests. Document/control/bytebuilt wrappers becomeactualp/r/ruby withmatchingrunend. The deliberately incomplete D23471 gets onlyrunopening, andD23785's heavy-live-runs substitution staysatparagraphend outsideRuby-owningrun. The qualifier EOF/pieces source at D23502 also needs an owning run opening. Preserve its deliberately incomplete suffix, both scalar and language-byte counts, split relation and direct CT_Ruby assertions. Preserveallstandalonecounts0/1/reached/201, negative-2/BAD/property/namespace/heavy200x400payloads andalloldNone/error/raw assertions. Onlythree documentcounterassertionsD23240/D23315/D23677 need genuineouter-runbaseline accounting: establishactualemptyouterrun/model/oneconstructor, reset, parsewrappedfixture, snapshotbeforewriter/additionalparse, thenchecked_subbaseline againstUNCHANGEDinnerexpectation. Addactualmodel/retainedrawpremisesbeforecountclaims. Error branches use a separate genuine bounded positive, neverpretendErrprovidesmodel.

DocumentadmissionD14729andcapturequalificationD9279/workrefusalD9217-9223 precedeconstruction. Therefore a newlyreached earliercapture/resourcefailure is itsactualfrontier, not permissiontoshrinkpayloads/changebudget/removeBAD/replace-2/repinexpectedErrors. All originalfailed151/unsigned99streams andbothsourceepochsremainimmutable. Newbehavioraldiscriminatorsmustprove run-ownedqualifierreachesactualRuby andparagraph-directRuby staysopaque withactualmodel/rawpremises. No sourcelease, actualremediationpass, B3/provider/funding/formal/finalgatesfollowregistration.


## Q-S961-INT-586, EOF qualifier fixture owner exception

Register D1 from the independent Q584/Q585 contract review. The supposedly exempt EOF/pieces test actually builds paragraph-direct Ruby at retained D23502, then requires one scalar read and the complete language byte count through both contiguous and pieces qualification. Removing paragraph-direct dispatch while leaving that source unchanged contradicts those assertions. Its direct CT_Ruby calls remain genuine, but do not supply the missing run owner for the later qualifier calls.

Adopt the INT recommendation to include that one source opening in the migration. There are18wrapper sites across14tests. Add only the owning run opening after the paragraph opening for this deliberately incomplete source. Keep the Ruby payload, both closing variants,64KiB language value, foreign local scope, EOF semantics, dynamic split positions, scalar count1, language-byte assertions and standalone CT_Ruby calls unchanged. Add no closing elements or paragraph shortcut, and never repin the expected scalar count to0. The three separate document outer-counter exceptions remain exactly the previously selected three.

Correct the four current Q585 mirrors and retain their exact literal edit epochs in Q586-CONTEXT-EDITS. Historical pass1 and the original source/runtime failures stay unchanged. A different corrected contract pass must reach zero defects, smells and nitpicks before source selection. No product change, new runtime pass, source lease, provider or final acceptance follows this correction.


## Q-S961-INT-587, current planning prose punctuation

Register the actual prose gate failure57834,19 reported lines containing22 prose semicolons in new current planning and shared-record sections. Adopt the INT recommendation to replace those prose separators with full stops and clear sentence wording. Apply the same corrections to the three current progress mirrors. Code, historical reviews, source images, runtime results, algorithms and policies are unchanged. Q587-PROSE-EDITS records the exact current-file transformations and inverse epochs. A passing prose check and independent focused metadata assessment must confirm the repair. No formal status or source lease changes.


## Q-S961-INT-588, exact revision-local Ruby observation domain

Register the source author's cross-image producer-premise correction and the missing explicit Ruby event restriction in the F346 retained-insertion feasibility contract. Exact frozen text54f3 RunContent at9142 has no Ruby variant. Its real Ruby producer is the qualified paragraph branch23060, CT_Ruby::from_raw_with_texts/from_raw at23071/23078, followed by accepted base_runs/rubies insertion23080 to23100 with None run-source entries. The preceding author message mixed F358 inline topology into F346. That message and Root's provisional typed-run instruction are superseded, and no typed-run guard or fabricated fixture was implemented.

Adopt the INT recommendation to mark only the revision-local availability output unsupported at this actual qualified paragraph Ruby dispatch before its old parse/flattening work. Preserve all semantic parsing, old error order and outer observer behavior. Do not add a RunContent variant, another reader or a final model census. This first retained-insertion slice cannot advertise complete observations for descendant Fields through this unqualified producer. Preserve whole-paragraph first Pending even when positives are withheld.

Add the real event to the source proof and genuine negative controls with identical diagnostic/fixed tests. Exact supported ordinary insertion positives remain required. Different focused contract/source assessment must confirm the actual event, unchanged old behavior and preserved controls before execution. No new product behavior, formal status, Source/provider/funding or full B2/final qualification follows. Q588 belongs to existing S96.1 F346, with no duplicate feature.


## Q-S961-INT-589, revision slot iterator lint

Register the actual strict101 at fixed text3d01b16c23236, clippy::unused_enumerate_index. All-target check passed0, but the unconditional enumerate index is used only inside cfgtest observation code and is discarded in the normal library. Fixed LIB and bodies were not run. Preserve the exact failed JSON/stderr/exit and source image. This is actual lint feedback, not a newly observed semantic failure.

Adopt the INT recommendation to retain the old unenumerated semantic iterator and carry a cfgtest-only checked next-slot counter initialized from the actual revisions.len before extension. Consume one actual slot per moved element only when observing. Preserve exact slot alignment/overflow Pending, iteration/tuple/drop/error order, no second scan/allocation and no lint allow. Do not derive actual identity from a metadata-vector length. Only existing private text.rs may change in a distinct correction phase. All five new tests,21 prior observers, immutable core/doc/revision/control and old assertions stay exact. Different changed-source assessment precedes new affected execution. The original failed runtime/source epoch remains UNPASSED and immutable.


## Q-S961-INT-590, revision first-Pending condition lint

Register the separate actual strict101 at fixed text3d01b16c23443, clippy::collapsible_if. The nested tuple-availability and parent.pending.is_none checks trigger strict lint in the test target. Adopt one combined let-chain condition, retaining the same evaluation order and first-parent-Pending precedence. No metadata cause, old constructor Result or Some/None/Err behavior changes. No allow or assertion weakening. Preserve the original failure and apply only this exact condition edit alongside Q589 under the same bounded correction source phase. Compiler/strict/fixed LIB and bodies remain actual future gates, with no provider/formal/final claim.


## Q-S961-INT-591, producer group batch return boundary

Register the concrete cross-crate handback gap found during the F355 mutable-join analysis. Retained D62bc ParagraphSourceRoot3200 keeps body_slot private. locate3228 returns only borrowed Weak/input/target. Actual bind3656 knows each real staged body slot, but finish3666 and scoped observed reader8219 return only Vec<ParagraphSourceRoot>. That cannot populate Q559's producer-certified contiguous BodyRootPublicationLink.rows in Native without the explicitly forbidden later grouping traversal. This is an unimplemented contract boundary, not a new runtime or compiler failure.

Adopt the INT recommendation to form immutable group metadata at the actual lower bind/finish producer and amend the existing observed-reader metadata return to include both the existing row vector and a plain Vec<(usize, Range<usize>)> of actual body_slot and contiguous row range. No new named public carrier, getter or method. Keep locate and private Original-map access unchanged. Produce and validate grouping from the actual reader insertion/batch relation, never a later model/Weak/equality search. New batch storage needs checked/fallible growth and existing old-Result/Pending/needed policy. Native consumes these certified slots/ranges at the fresh successful read handoff. Hinted/kept reuse cannot manufacture them.

This is an explicit amendment of the proposed public reader signatures and inventory, requiring governing-plan/consumer/HLD10 and three-host SemVer/F321 reconciliation. It is not an already available API or a source lease. Preserve all old reader/runtime epochs and actual input/package/COW/Original/error gates. Different assessment of the exact revised signatures and producer mechanics precedes source.


## Q-S961-INT-592, sibling publication delivery policy

Register the separate sibling-delivery contract gap. The proposed group records input/birth/current/rows, but a singular selected-row publication can lose a previous sibling edit. Adding one Option row index is insufficient, and rerunning a whole-control writer once per row would alter work/copy behavior. The first alignment example cannot qualify all-sibling publication by itself.

Adopt the INT recommendation for producer-backed all-row delivery through ONE whole-item emission. Keep the existing group row range as the complete group authority, avoiding a new per-edit selected-row set. Amend the already selected target-aware entry/context contract to carry a borrowed slice of actual target/declaration tuples for that group, with substantive matched delivery at each real CT_P invocation and exactly-once validation after all reached old writer/admission work. Preserve a single whole-control writer, old Source/read-map/Field/lease/admission and Q573 error priority. Cache reuse must prove that same completed delivery identity, not merely reject a cache or trust ordinary Source equality.

This choice needs exact signature/borrow/initializer/caller and cost review, including extra per-row declaration/matching work and checked storage. It adds no method/carrier, Source quota or funding credit. Require actual one-sibling then two-sibling preserving edits, repeated same-row edit, wrong/stale root and cache controls without claiming mutable table navigation or170-wrapper closure. This is a bounded contract decision with fresh input/package association and Original still unqualified. No source lease, public API availability, provider or formal/final acceptance follows.


## Q-S961-INT-593, natural Ruby dispatch strict condition

Register the actual layout strict101 at enginee9e9041013166, clippy::collapsible_if. The same finding is rendered for lib and libtest, not two different defects. All-target layout check passed0. Fixed LIB and bodies are unrun and no saved159 exists in this epoch. Preserve the original source/JSON/stderr/command/exit. The exact dispatch span13161 to13175 is byte-identical in before engine248da384 and fixede9e90410, so this is pre-existing private-prototype source feedback, not a demonstrated metric-formula regression. No old baseline strict execution is claimed.

Adopt the INT recommendation to combine only the actual RunContent::Ruby match and following fallible ruby_inline_item Some match into one let-chain. Preserve variant-first evaluation, the single real shaping call and its old question-mark error, None behavior and one item push. No clamp, geometry, default, parser, writer, source role, quota or test assertion changes. No lint allow. Root owns one bounded existing-engine-only correction after the prior source author and Rust lane ended. The complete test module, including four common new controls and the sole E1 successor, remains byte exact. Other five images and all other source stay unchanged.

Seal the original failed runtime as UNPASSED, keep the actual diagnostic158 four intended metric REDs and historical PASS, and use a distinct corrected source/runtime packet. Different changed-source assessment precedes actual affected check/strict/LIB/body execution. The unchanged diagnostic is reusable only with explicit source/test preservation, not by inventing a rerun. Native positioned/pagination, Word/ink, full B1-B4/provider/funding/formal/final gates remain open.


## Q-S961-INT-594, root registration reuse and owning captured map

Register the concrete consumption/ownership refinement from the exact lower B3 analysis. Frozen V1346 emits revision content before refresh/reparse and later enclosing serialization. T28333 reaches the same Ruby write_owned path as direct dispatch, while T28464 legitimately skips it for source_matches. T28291's consumed bitmap belongs to one cached matching pass. Those actual paths do not justify root-global exclusive consumption. The proposed extra emitted_once latch also has no present semantic consumer under Q582's complete-root first-cause policy and must not be introduced merely for observation.

Adopt the INT recommendation for reusable registration/lookup only when the same occurrence is proved by actual current owner plus born Weak/range and captured-map identity. No address-only or equal-byte match. Remove global consumed/ever-emitted state and any all-rows-visited requirement from the current root registry design. Preserve the actual cached matcher's per-pass uniqueness rule. Conflicting or changed descriptors, clone/relocation, direct-frame uniqueness and missing-born cases retain explicit correspondence/disposition gates. A metadata lookup never grants work, Source or replay authority.

Actual WordFieldInput.map is already Arc<WordSourceMap> at D3566 to3569, constructed by the existing capture at3899 to3903. At T11972 to11992 the constructor borrows the real captured input, then Typed success publishes the actual content/read facts. Keep the already selected captured pair Option<(ParsedRubySource, Arc<WordSourceMap>)> using Arc::clone of that actual map after the constructor loan ends. This clones neither the seven-vector map nor the separate Field registry. No new fallible owned-map-slice prerequisite or independent Arc registry is required for this route. The earlier normal analyst's proposed map-copy prerequisite was unselected and is explicitly retracted, not represented as available code.

The minimal proposed root registration stores current address, born descriptor and owning captured-map Arc only. Retain the actual root capture allocation/shared direct-root owner and first typed cause. Completion validates context ownership/failure custody, not visitation completeness. Count existing allocation footprint, enlarged ParsedWordRubyFacts vector elements, map retention and Arc/Weak increments, checked registration growth and lookup work. Existing semantic capture/map construction remains real work. Actual descriptor/current-raw matching, repeated-frame disposition, poisoned/context completion and Native deferred-cause transport remain unqualified before source selection. Reconcile current governing wording and obtain different assessment. No code lease, new quota, provider, B3/formal/final approval follows.


## Q-S961-INT-595, grouped reader return type complexity

Register actual F355 fixed strict101 after fixed all-target check0. The grouped-reader fixed document2225121f reports clippy::type_complexity at finish3695 and observed public returns8251 and14987. Six compiler-message emissions cover the same three sites in lib and libtest. The fixed LIB and bodies remain UNRUN, with no saved162 in this failed epoch. Diagnostic161 compiled0 and its three bodies retain two intended missing-group REDs after genuine first w/no-BOM premises and one complete negative PASS. Preserve every original source, command and stream.

Adopt the INT recommendation for ONE private transparent type alias ParagraphSourceRoots naming the existing tuple (Vec<ParagraphSourceRoot>, Vec<(usize, std::ops::Range<usize>)>). Use that alias only in the existing finish return and two existing observed reader inner Results. This is a spelling reduction, not a new runtime wrapper, exported carrier, method, getter, conversion, trait, allocation or failure policy. Keep groups storage and every expression, read/core/finish order, body/Source/capture metadata, caller and the complete test module byte exact. No lint allow. This narrowly supersedes the selected source preparation's prohibition on any new type name only for this private alias. No new product file or public type is selected.

Ruby owns one bounded existing document-only correction after the previous source author and actual Rust lane ended. Save a distinct complete before/corrected source packet with literal inverse, all219 other fresh Rust/Cargo inputs and whole test-module protection. Different changed-source review precedes affected check/strict/LIB and new3 plus prior26 execution. Reuse the original diagnostic only with explicit type-only/test preservation, never relabel a rerun. Seal the original failed epoch as UNPASSED. No Native/Q592/COW/Original/funding/provider/formal/final qualification follows.


## Q-S961-INT-596, after-PAGE publisher citation correction

Register the independent F346 after-PAGE contract pass1 supporting-anchor nitpick. In frozen textb03ced45,17229 is coverage.splice, while actual runs.splice is17234. The owns_current_result branch starts17090 and actual field_span_runs call starts17198. Root directly read those actual statements and adopts literal correction in the sole plan/progress mirrors, identifying actual registration17221 before semantic splice17234. Preserve original review, source/tests/runtime, chosen non-transfer mechanism, old assertion successor and all pending gates. Require different focused successor assessment before source selection. No product fault, source change or executed result is inferred.


## Q-S961-INT-597, inventory review capture replacement citation

Register the supporting-line nitpick in the ended F358 inventory-operations contract pass1 at review line25. Frozen textd190fa61 replaces template_word_capture at4743. Line4744 instead starts the returned lease. Root directly read those actual statements and adopts4743 as the correct replacement anchor for all current use. Preserve the original review unchanged. Its substantive capture/lease/Root/error-order assessment and source/runtime identities remain unchanged. Obtain a different focused citation assessment with the next writer contract review. This is a citation correction only, with no source, semantic design, test, runtime or availability change.


## Q-S961-INT-598, diagnostic source recipe scope label

Register the Source163 reconstruction scope-label defect noted by the after-PAGE evidence author. The literal scope says fixedtext, while its actual text.diagnostic.rs path, e9f2790e hash and every actual compiler-input row correctly describe the diagnostic. Root confirms the payload is correct and adopts the separate SOURCE163-SCOPE-CORRECTION.json field-only clarification. Preserve the original recipe, sealed237-member runtime and all source, hashes, dictionary, command and body outcomes. The corrected role is diagnostic. Require a different focused assessment with the runtime review. No source replay, changed compiled input, test or formal status follows.


## Q-S961-INT-599, own-declaration lexical validation provider

Register the concrete Q592 header-validation gap. Actual FieldXmlStart::push escapes and reserves attribute data but does not validate XML QName grammar or reserved namespace bindings. Matching core xml.rs keeps those low-level predicates private. Q378 requires new own-input validation at the selected header before descendants, so final Source admission is too late. Preserve the source author's harmless prewrite guards and existing partials, with no compiler or product failure inferred.

Adopt reuse of existing public oxml_core::xml::validate_strict_xml_1_0 for caller declaration INPUT ONLY. For each requested prefix/URI pair in input order, construct a checked bounded neutral Empty element containing only that one encoded declaration. First require the constructed attribute view to contain exactly the complete requested declaration key once, no additional attributes or content. Use existing quick-xml attribute handling for that shape check, then the existing format-neutral lexical validator for NCName and reserved-binding rules. This avoids a copied Unicode grammar or new core API. The temporary input fragment is not an OOXML owner, source, constructor input, origin proof or work allowance. It is not reparsing the actual document/owner. Core and all old owner readers remain unchanged.

Preserve selected current-own equal/conflicting and duplicate-input policies, actual URI decoding and input order. Check QName, escaped URI, syntax and representable allocation lengths before temporary buffers, count the real lexical/attribute scan, scopes, buffers and byte work. No free materialization, arbitrary prefix cap or universal non-Field quota. Stop if actual bounds require incompatible funding/admission. Map a reached lexical failure through the selected new own-input InvalidValue path, retaining its diagnostic payload, not the deferred target/Pending channel. The new validation remains after old header attributes/paraId and before qualification/children.

Diagnostic and fixed share the real new own-input checks and visit/caller pipeline. Diagnostic omits only actual declaration installation. Fixed installs only after the selected validation, with all old None calls unchanged. This explicitly permits this bounded input-only lexical scan as the Q592 prerequisite, not an additional owner-parser pass. Different focused contract assessment precedes implementing this validator, while mechanical context preparation may continue in durable partial images. No public callable, source/provider/formal/final approval follows.


## Q-S961-INT-600, cached Ruby occurrence registration provider

Register the concrete missing cached-domain provider found during the sink blueprint. Frozen direct returned_run_inputs only enqueues actual Some run facts. Ruby-line projected Field slots have no direct ParsedWordRubyFacts capture pair, and WordBlockComponent/returned_path_owner has no Field-cache route. The separate cached Ruby emitter at T28324/T28333 instead consumes existing frame-local matched_cached_ruby_sources views. A genuine successful temporary-sink Ruby frame cannot obtain a direct capture registration merely from that model or shared Root.

Adopt an explicit cached-domain adapter/provider investigation based only on the actual cached matcher/view/source/map relation and real copy/refresh handoff. Preserve direct capture-local registrations and the cached matcher's per-pass uniqueness policy. No manufactured ParsedWordRubyFacts, address/equal-byte origin, captured-map reassignment, fake Root registration, blanket missing-domain fallback or new Source quota. Source selection must either qualify this real provider or retain the required cached positive as a hard prerequisite. A direct Root Ruby containing an ordinary Field may prove ignored temporary writes and copied parent coverage, but is not a successful separate cached-Ruby sink control.

Keep exact ownership/map/descriptor/current-state/error-order and cost choices open for different review before implementation. No raw replay, Source/provider/formal/final qualification follows. This names a concrete source-selection prerequisite, not an executed product defect. Original proposals and artifacts remain unchanged.


## Q-S961-INT-601, table-control target invocation membership

Register the concrete Q592 source-preparation stop. TableControlParagraph carries table/control/paragraph references, but table-root initialization plus a CT_P-only visit cannot establish the named control relationship. A real table and paragraph paired with a foreign control could otherwise match. No slot/path in this variant or model search can supply that missing invocation proof. Preserve all unsealed six-image baselines/partials, with no live source or compiler result inferred.

Adopt actual CT_Sdt enter/leave witnessing in the same private delivery owner. Keep visits0/1/2 unchanged and add a separate checked/fallibly allocated per-row control-scope byte vector,0 inactive and1 active. Check both required byte lengths/representability and count both capacities and reserves. If either optional buffer cannot complete, retain the first metadata Pending and finish all old work without indexing partial state or returning successful Source. None retains absent delivery.

After the existing real control admission/preflight, enter the actual CT_Sdt invocation before its body. For each row requiring that exact named control, mark its scope active by actual reference identity after root-kind/current/input preconditions. A repeated active entry is deferred invalid metadata rather than a growing counter. Nested other controls leave the named outer scope active. At the actual paragraph visit, require the row's named control scope active as well as its actual paragraph match. This proves the selected ancestor invocation, not an assumed nearest parent or Source origin. Table-root identity remains separately required. No model traversal, copied scope snapshot or new public carrier.

Explicitly leave after both actual old control outcomes, with no Root/delivery loan across old writer calls. Capture the complete old body Result and preserve old cleanup/drop order before the leave bookkeeping. A later descendant/Field/write Err stays its old Err. Scope entry, mismatch or leave metadata errors keep the same deferred first-Pending boundary after whole-owner extraction, lease drop and Source admission. Clear the actual scope without allocation or a Drop finalizer. Do not create another control writer or add an eighth argument.

Require genuine valid nested/table-control positives and a negative combining actual table and paragraph with a separately parsed foreign control, plus an actual sibling control that is not the paragraph's selected ancestor. Preserve direct/control/table cases, old None/error controls, all existing assertions and Q599 shared own-input validation. Root source phase remains stopped at this contract gap until DIFFERENT focused assessment. Scope/caller adaptation and actual borrow/type/cost/runtime remain unexecuted. No Native/package/COW/Original/cache/funding/provider/formal/final qualification follows.


## Q-S961-INT-602, reconcile the earlier own-start declaration contract

Register the concrete current Q592 reconciliation gap against immutable OWNER-START-CONTRACT.md79-91 under F-X355-owner-start-contract-20261121. Its83 already rejects repeated declaration names even for equal URIs. Its85-89 require private decimal namespace escaping and actual qualification of a nonempty new Empty-Publication plan. The current Q592 Empty sentence was too broad, and generic FieldXmlStart::push cannot stand in for that escaping. No wrong validator/header code had been written. Preserve existing partials and the original contract/reviews.

Adopt the unchanged earlier semantics explicitly. Inputs are decoded full declaration names, exactly xmlns or xmlns:NCName, with decoded URI strings. They are not bare prefixes. Reject an ordinary attribute name. Scan in caller order without sorting or deduplication. A second identical declaration name refuses even if URI-equal. Equal already-owned binding stays verbatim and adds nothing, conflicting owned URI refuses, only missing declarations append. Q599's exact one-key shape must also establish the namespace-declaration kind before the existing core lexical validator.

For these NEW generated additions only, derive escaped_attribute_len and checked syntax/name/buffer lengths, encode with append_escaped_attribute preserving TAB/LF/CR as decimal references, and use existing push_raw for the encoded value and its actual start reservation. Do not use the generic namespace selector or change it globally. Apply the same decimal representation to the bounded Q599 input fragment so the lexical check assesses the requested logical URI. Count temporary bytes, copies, parser/scopes and existing actual reservations or admitted-size derivation. No claimed free work, new allowance or arbitrary cap.

None and an empty own-declaration plan retain old Empty behavior byte exact. A nonempty new plan on Empty qualifies the actual start even in Publication before deriving child/own scope, so its QName still resolves to the Word paragraph namespace. Nonempty paragraph processing retains old attributes/paraId before additions, qualifier and descendants. Q378 owns new-input timing, Q599 owns lexical validation and Q601 owns the named-control witness. Target Pending remains separately deferred behind complete old results. The live plan/progress Empty sentence is corrected in both mirrors, with no other algorithm changed.

Require a DIFFERENT focused assessment before implementing this header reconciliation. Source preparation may continue other mechanical/fixture work. No source, actual runtime, Namespace model policy, public inventory, provider/formal/final change follows this clarification of selected input rules.


## Q-S961-INT-603, actual Ruby source-map vector count

Register the concrete F358 design wording mismatch. The selected sink blueprint in .claude/plans/F-X358-design.md:3002 calls the actual WordSourceMap storage seven vectors. Direct captured-map paragraphs also use seven-vector wording. The actual pinned document.rs:324-332 has length plus six Vec fields: pieces, word_events, publication, publication_windows, publication_owned and ordinary_owned. Separately proposed F353 suffix metadata does not change that actual base layout. This is a design fact correction, not an executed product failure.

Adopt a governing correction that names the actual six vectors and distinguishes existing source storage from proposed metadata. Preserve the historical proposal, actual source, sealed evidence and all old outcomes. The active sole F358 plan/progress author records this correction with its cached-domain proposal, followed by a DIFFERENT independent assessment. Recount any relevant real copies, nested payloads and allocations against that layout. No full-map-copy prerequisite, free work, source lease, runtime rerun or provider/formal/final qualification follows from correcting the count.


## Q-S961-INT-604, new error assertions require an unavailable Debug bound

Register actual all-row diagnostic LIB60018 failure under F355. The compile exits101 before any executable, catalogue or body. Eleven E0277 errors come from new unwrap_err or expect_err calls whose Ok type is ScopedWordSource, which intentionally has no Debug implementation. Frozen all-row-writer-source/diagnostic/document.rs:37062 and :37454 are representative actual compiler citations. This is compile feedback, not a semantic missing-declaration RED.

Adopt explicit Result error extraction in the six new common controls, preserving their exact expected error variants, payloads and genuine premise assertions. Do not derive Debug on the public Source type, add a new trait/helper or weaken an assertion. Apply identical common-control corrections in diagnostic and fixed. Preserve the original sealed source, clean source review and failed build streams as their actual earlier observations. A different affected-source review precedes a new actual compile.

## Q-S961-INT-605, table namespace locals shadow the new writer context

Register five actual E0308 errors from the same failed diagnostic compile. The selected cell, row and table writers name their new WordWriteContext parameter context, while their existing namespace Vec is also named context. Descendant calls therefore pass the Vec rather than the writer context. Frozen all-row-writer-source/diagnostic/table.rs:2920, :3425 and :4008 are actual compiler citations. No body or type-success result exists.

Adopt renaming only the new writer-context parameter and its actual forwarding uses in those three existing algorithms. Preserve the old namespace locals, source scopes, emission, allocation schedule, old test modules and all writer behavior. No new argument, wrapper or algorithm is needed. Preserve all prior source/build evidence and require a different affected-source assessment before Root recompiles. These two compiler findings grant no provider, runtime, funding or formal/final qualification.


## Q-S961-INT-606, identify the reached own-input rejection countercase

Register the actual corrected diagnostic body5 frontier under F355. Corrected LIB36163 completed0 with zero compiler messages. Saved1676bc44d3c5186cb65c63f18df59d46167167d8e7852514b4fa2dd9af88e81a009 has its own1375-case catalogue. Bodies1/2/4 reach genuine missing-declaration failures after their old model/Source premises, body3 passes, but body5 unexpectedly receives Ok in its invalid-declaration loop at all-row-writer-compile-source/diagnostic/document.rs:37322. The exact loop row is not identified by the existing static panic message. Body6, later own-input controls and fixed execution remain unrun.

Adopt a narrow identical diagnostic/fixed test-message correction that reports the current declaration pair when the existing rejection assertion gets Ok. Preserve every literal input, order, old premise, expected variant and error payload. Do not remove the case, guess which row passed, alter public Debug, weaken refusal or change product policy to match an unidentified result. Require different affected-source assessment before the next actual compile. Once the real case is identified, record its source-backed cause before selecting a product or fixture correction. The current compiled epoch, all streams and saved167 remain immutable. This is an unexpected test frontier, not intended missing-declaration RED, a complete rejection pass or a provider result.


## Q-S961-INT-607, require a real current-owned binding in the declaration fixture

Register the actual identified Q606 countercase under F355. Q606 LIB65662 completed0/zero compiler messages. Saved168bc03f878aa8cc25b074174dce32e1e3d4e659cc2e9557fd054fc86fcf3dcb590 has its own1375-case catalogue exactly equal167. The one rerun reports the FIRST loop pair xmlns:a with urn:conflict receiving Ok, at contextual diagnostic document.rs:37323. No other row or later own-input control ran.

The fixture's original paragraph has only a namespace declaration. Frozen all-row-writer-source/diagnostic/text.rs:817 skips namespace declarations in RootAttributePlan::read, :860 returns no record without ordinary attributes, and :18496 builds an empty-root paragraph only from that actual optional record. Its current emitted start therefore has no owned a declaration to conflict with. Earlier equality to legacy output did not prove that missing current-own premise. This is a fixture qualification defect, not an executed product namespace-policy violation.

Adopt adding one authored a-qualified ordinary attribute to that same parsed paragraph and explicitly assert the real retained current binding and attribute before equal/conflict checks. Keep the actual reader/Source/owner emission path, all declaration pairs and their order, exact rejection expectations, decimal/Unicode/reserved/default checks and separate true Empty qualification case unchanged. Add no model, Source, registry or namespace-state assignment. Do not change RootAttributePlan or the new header validator to preserve an otherwise unused declaration. Preserve every earlier source/runtime/saved executable and obtain different affected-source assessment before execution. Any remaining earlier premise remains its actual frontier. No product, provider, funding or formal/final change follows this fixture repair.


## Q-S961-INT-608, complete the lower observation extraction caller scope

Register the F358 source-preparation scope stop before live edits. The selected optional observation destination on existing NormalizedWordOutput extraction also reaches six actual production calls outside the four-file lease: Tree2 content_control.rs:1080, numbering.rs:507/:2300/:2573/:2652 and styles.rs:1241, under crates/rdocx-oxml/src. Each receives the real emission source-record output. Root read those actual call sites, and the source author completed the receiver/constructor census against Source160. They cannot remain unchanged when that existing signature gains its selected operand.

Adopt extending only the mechanical caller wave to these three existing files with six explicit None destination operands, preserving actual writer/extraction/output order, return values and all other bytes/tests. Require exact ordinary-domain or existing explicit unsupported-route proof for each None, not fabricated successful observation. The blueprint already names the control extraction as None. Add no forwarding extractor, public API, namespace permission or new algorithm. Preserve Source160, all durable unsealed four-file partials and every old source/runtime. The sole F358 author appends this exact scope note and seals the direct receiver/caller facts before a DIFFERENT focused assessment. Resume the existing source lease only after Root consumes that assessment. No Cargo, source/provider readiness, funding or formal/final claim follows.


## Q-S961-INT-609, name the private all-row target type

Register actual fixed strict-Clippy feedback under F355. Q607 fixed sequence88244 check completes0, then strict completes101 with two compiler messages for the same private source_model_body_item_from_read_core targets type at document.rs:7836, one lib and one lib-test instance of clippy::type_complexity. Fixed LIB was not started, no fixed executable/catalogue/body exists, and next saved172 remains unused. Diagnostic171 and its actual two bodies remain unchanged.

Adopt one private transparent alias for this existing borrowed target/declaration type and substitute it only at the flagged private signature, preserving all independent borrow lifetimes and the exact underlying tuple/slice/reference/Option representation. Keep the public signature, every expression/caller/test and all error/ownership/work behavior exact. Add no lint allow, public carrier, wrapper, struct, trait, type-generic parameter, clone, allocation or new algorithm. This follows the earlier Q595 private alias policy, with actual compiler/strict/borrow qualification still required for this new alias. Preserve the failed strict epoch and require a DIFFERENT affected-source assessment before Root recompiles. No product/provider, runtime, funding or formal/final change follows.


## Q-S961-INT-610, retain a proved contiguous Ruby copy run

Register the concrete F358 source-preparation join before passive rewrite implementation. The required dirty-Field plus Ruby-edit positive reaches update_nested_field_frame then update_complex_field_frame at frozen B3 before/text.rs:26373/:26379-26381 and :30532. rewrite_scalar_record emits retained events at :30759. retained_event_plan at :27807 returns up to three actual delimiter/payload copy pieces per event, with actual suffix addition at :27853. A literal one-individual-piece containment rule cannot carry a whole required Ruby span through that real event sequence. No executed positive or product failure is claimed.

Adopt a bounded governing clarification: fold only consecutive already validated copies inside ONE actual transformation with the same input/output domain pair, requiring both input.end equal next.input.start and output.end equal next.output.start. Flush at generated, unproved, discontinuous, reordered, overlapping or domain-changing boundaries. Apply the existing complete-span rule to that proved contiguous run, not a guessed byte envelope. No byte search, new reader, Source permission, typed-owner recovery or second transport is selected. Preserve every old write, map and Result point, with new metadata failure deferred behind all old results. Count tracking, scans, real accepted-row growth and storage. Require genuine dirty-rewrite positive and actual gap/domain/copy negatives, not manually assigned batches or lowered limits. The sole F358 author seals exact source/caller/domain/interface/cost facts and matching plan/progress clarification for DIFFERENT focused assessment before implementing this join. Preserve all partials and Source160.

## Q-S961-INT-611, correct the pinned cached-Field route anchors

Register the related factual citation mismatch in the selected Q600 proposal at .claude/plans/F-X358-design.md:3193 and ended cached-origin/checked-materialization reviews. On their pinned d190 text image, the actual is_unchanged check is :26304, the unchanged-instruction conditions are :26330-26332, nested update is :26373 and dirty update is :26379-26381. The prior :26313 points to a call argument, :26323 to original_dirty destructuring and :26387 to typed-cache processing. The intended semantic route remains real.

Adopt an explicit governing source-anchor correction alongside Q610, preserving all ended reports, historical proposal bytes, actual semantics and runtime/source evidence. Name actual statements rather than a nearby blank, argument or different branch. Correct the new copy-plan references to its actual definition :27807 and three-piece return :27809. This is citation correction only, no changed predicate, new supported input, rerun or provider result. Different focused assessment precedes adoption and source resumption.


## Q-S961-INT-612, correct leaf-root attachment source anchors

Register independent leaf-root transferred-result contract pass1 N1, with zero defects and smells and one citation nitpick. The new proposal at F-X346-design.md:1043/progress745 calls frozen mixed-owner text14139 the complete-geometry qualifier, but that line is a closing-root predicate. Actual complete_complex_result_geometry starts14159 and its three marker conditions are14234-14236. The proposal at plan1067/progress769 cites14825 for OrderedFieldResult installation, but that is a brace and the actual assignment starts14828. Root verified those exact source statements.

Adopt only those current-proposal anchor corrections in both sole mirrors, preserving every mechanism/test/source/runtime and all preceding historical bytes and ended reports. The original author prepares exact before/after/inverse and a governing correction note, then a DIFFERENT numbered successor assessment must clear N1 before source selection. No product defect, runtime rerun, provider or formal/final advancement follows from this citation repair.


## Q-S961-INT-613, correct Native main-part installation anchor

Register independent F355 Native replay-selection contract pass1 N1. The new proposal at plan1530 and progress1467 cites Native32140 for main_part_blocks installation, but that line closes the preceding block. Actual assignment is32141. Adopt only the current proposal literal citation correction in both sole mirrors, preserving mechanisms, source, runtime, historical sections and ended review. A different numbered successor review must clear the citation nit before source selection. Full Native caller/read-window qualification remains open.

## Q-S961-INT-614, preserve actual assembled Ruby output domain

Register the F358 source author's concrete assembly join before expanding passive rewrite implementation. assemble_cached_source_edits assembles actual Raw/Literal pieces into its own output buffer and may merge observations from distinct temporary Ruby sinks. That output cannot inherit an arbitrary child sink identity. Adopt bounded design preparation for a local instance of the same DirectRubySinkObservation owned by the actual assembly, accepting only actual copied-piece translated batches after old assembly success. Preserve mapped_source_record as the sole synchronous forwarding transport, every old Result priority and explicit metadata debt. No generic Vec observer, fabricated identity, new Ruby registration, map-based authority or byte-equality join is selected. Exact source anchors, ownership/interfaces, old error chronology and real storage/work costs require a different focused contract review before implementation of this join. Current selected source partials remain durable and unsealed.


## Q-S961-INT-615, preserve actual cached parent owner lifetime

Register independent F358 Q614 contract pass1 medium defect at CONTRACT52 and frozen before/text.rs28547. The bytes: _ and word_map: _ patterns do not bind or move those fields. Only ruby, partition and previous_error move. The remaining parent Cow bytes and optional map stay in the partially moved input until the actual early return28558 or full return28618. Ending the raw slice loan is not destruction of its owner. The current contract incorrectly places byte disposal at destructuring and understates coexistence with later map/view/partition and observation completion work. No applied source bug is claimed.

Adopt the bounded correction: distinguish partial move, borrow ending and actual destruction in the standalone current proposal and sole mirrors. Preserve ignored bytes/map ownership through the actual return/drop scope, without an explicit early drop, clone or source rewrite. Keep the current key capture placement if useful, but remove its false pre-destruction rationale. Count old bytes/map overlap with numeric plan, parent/current replacement translated slots, local header and copied rows. Preserve every other mechanism, old Result order, current partial and ended report. The original author seals exact before/after/inverses and a governing correction for a DIFFERENT numbered successor review before assembly implementation resumes.


## Q-S961-INT-616, remove checkpoint prose semicolon

Register actual prose_check session6212 exit1 at F-X346-design.md1124. The new leaf-root source checkpoint uses a prose semicolon between diagnostic and fixed hashes. Adopt only its replacement with a full stop and capitalized next sentence in both sole mirrors. Preserve all source, runtime, hashes, source packets and ended reports. Root records exact byte correction evidence and reruns the affected prose check. Independent source assessment may consume this bounded metadata repair without a compiler or body rerun.


## Q-S961-INT-617, adapt actual lower table context callers

Register the lower writer-envelope source author's bounded caller-scope stop. Frozen table.rs has an actual WordWriteContext constructor at254, the cell constructor2871 and explicit type2874 onward, plus row/table constructor and signature consumers3365/3378 and3948/3961. The selected independent request/model/declaration lifetimes and optional actual output counter cannot be added only in document/text while leaving these callers unchanged. Root verified representative actual statements at254 and2871/2884.

Adopt mechanical adaptation of these existing lower table context constructors and explicit lifetime spellings only. Unobserved legacy constructors receive no counter, while actual propagated contexts keep their real invocation scope. Preserve all table algorithms, writes, old Results, public surfaces, complete57-test module and every assertion. The source author records exact caller census and full before/after inverse/protection for this third file. Any additional actual source file requires a further bounded stop and registration, not a blanket scope grant. Different complete affected-source assessment precedes Cargo.

## Q-S961-INT-618, keep new envelope debt behind existing delivery checks

Register the concrete lower writer-envelope pending-state interaction before implementation. Existing frozen document.rs3374 makes ParagraphRootDelivery.visit return before matching/declaring a target whenever its existing pending is set. Putting a new envelope reserve or geometry failure into that existing field can suppress the pre-existing own-input/declaration path and change an older error's priority. No executed or applied source defect is claimed.

Adopt a separate private first-failure channel for new disposable envelope metadata, without setting the existing delivery pending from new envelope work. Preserve every existing target/input/delivery check and all whole-owner write/extract/lease/Source-admission Results. Finish the existing delivery checks in their original order before selecting the new envelope failure. Record exact producer/consumer/initialization/drop/cost facts and keep new failed metadata disposable while old work continues. No error-payload classifier, fabricated failure fixture, new public state, Source permission or skipped own-input check is selected. Different affected-source review must verify this old-error boundary before compilation.


## Q-S961-INT-619, adapt remaining known lower context constructors

Register the exact extension of Q617's source caller census. Source172 comments.rs516 and footnotes.rs279 construct WordWriteContext with paragraphs None. Existing content_control.rs1710/1742/1756/1770/1784/2925 also construct it, with explicit lifetime uses2938/3020. Root read representative actual constructors in each file. These are real lower consumers of the selected context field/lifetime amendment. No Native or optional domain was inspected.

Adopt only literal absent-counter fields in those existing unobserved constructors and mechanical explicit lifetime adaptation. Preserve all algorithms, writes, existing control-scope propagation, old Results, public surfaces, full old test modules and every assertion. Real propagated contexts retain their actual shared sink cursor. The source author records exact complete-file before/after inverses and protected test modules for these three files alongside table. This exhausts the known-six lower caller scope and grants no further file or domain. Different complete affected-source review precedes Cargo.


## Q-S961-INT-620, preserve old test context constructors under the new field

Register the lower-envelope source author's exact test-module constructor exception. Source172 document.rs19907 and text.rs29991/37480 construct WordWriteContext in old tests. The selected added optional position field requires literal None initialization there, in addition to the declared17 old return-only call adapters. Root read the document and first text constructor.

Adopt only these three literal absent-position additions, with no assertion, fixture literal, algorithm, expected output or test-name change. Full old modules must recover exactly after reversing those three additions,17 declared return-only adapters and removing the new common controls. No broad formatter delta or additional test adaptation is selected. Record complete forward/inverse equations and obtain different full affected-source review before Cargo.

## Q-S961-INT-621, retain the real late declaration insertion boundary

Register the B3 source author's actual post-emission Root attachment boundary. Frozen F358 before/document.rs7826 declare_source_w14_on_root returns the original Source for no plan, or composes actual prefix, generated declaration and suffix after earlier output observation extraction. Earlier output rows have no selected transport through that insertion. Root verified this ordinary producer and representative actual caller7343. No executed failure or broad rebase support is claimed.

Adopt conservative required-Correspondence refusal only after all reached old declaration composition, Source admission and larger-root Results succeed whenever a real needed observation crosses an unproved insertion. Preserve all old work and errors. A length check may reject an inconsistency but cannot independently establish positive output correspondence. Use the actual producer outcome/domain and prove its real no-op versus insertion boundary, without a second plan pass, guessed offset, byte equality or hidden lexical transport. Late insertion rebasing remains explicitly unqualified. The author must record a bounded governing producer/caller/error/cost account for different assessment before treating that guard as qualified, while preserving current source partials and genuine controls. No public API, new source permission or full B3 grant follows.


## Q-S961-INT-622, bind the actual paragraph input range in the new control

Register independent lower-envelope source pass1 D1. New common control at frozen fixed/document.rs37689 binds locate as input_range, ignored, target, but the unchanged signature3521 returns Weak owner, input Range and target. The bound Weak is then used as a slice index and range start, so the new control cannot type-check. This is static source evidence, not an executed compiler failure.

Adopt only the new common destructuring correction to ignored owner, input_range, target, identical in both phases and retained common fragment. Preserve every input-range assertion, fixture literal, old test and product expression. The original source author seals exact before/after/full inverse and obtains different numbered affected-source review before any Cargo. Preserve the original failed source review and source packet.

## Q-S961-INT-623, correct actual observed initializer and late-call custody

Register independent Q621 contract pass1 medium D1. Frozen F358 document.rs7417 observed body-item method admits its real reader output and directly returns Source at7455. It has no late-w14 call. The proposed7508 initializer and7520 call belong to ordinary source_model_notes beginning7470. Following the proposal's five-entry assignment would omit the actual observed body-item batch and target the wrong ordinary producer. Root read both complete relevant method boundaries.

Adopt a coordinated contract/census/governing-note correction: actual five observed initializers are7395,7455,7682,8277,8354. Only four observed methods have a late-w14 branch. Preserve body-item's actual admission/direct-return order and moved batch without inventing any planner or late call. Ordinary notes7508/7520 remains in its ordinary domain with None unless separately authorized by a real producer. Correct all dependent five-initializer/four-late-branch lifetime, control and cost obligations, preserving actual producer semantics and all prior source/evidence. The original author seals exact correction/full inverses for different numbered successor review before Q621 implementation is selected.


## Q-S961-INT-624, use the real typed-run cache state in the envelope control

Register actual envelope diagnostic saved175 body4 exit101 at document.rs37935. Its real read-born simple Field and set_cached_runs successfully change OLD to NEW&VALUE, but stored_ordered_result is None, contrary to the fixture's Some assertion. This occurs before the legacy emission or new envelope call. Bodies1-3 reach intended new geometry failures, bodies5-6 and all fixed gates remain unrun. The failed epoch is preserved.

Root inspected the actual unchanged text.rs setter6605/6637-6669, stored accessor7443 and cached_result_runs7451. When no ordered owner exists, the real setter retains no ordered paragraph and installs checked typed_cached_runs. is_unchanged8166 rejects that typed cache for replay. Adopt a source-backed fixture correction that explicitly proves the actual absent ordered owner and exact public cached_result_runs representation after the real setter, including the new run count/text, while preserving all input/output literals, old assertions outside this mistaken premise and product behavior. Do not manufacture an ordered owner, weaken the dirty-Field producer, assign private flags or reroute to another operation.

The original author records exact corrected state/caller/temporary-Field-record source proof and full before/after/inverse for identical common4 in both phases. Preserve source175, its failed setup and unvisited later frontiers. Different affected-source review must pass before another compiler or body run. No product defect, positive output envelope or provider/final credit follows from the setup failure.


## Q-S961-INT-625, name the repeated borrowed envelope vector type

Register actual Q624 fixed strict-Clippy exit101 after fixed check0. Four compiler emissions, two each for lib/lib-test, identify two actual type_complexity sites at document.rs7900 and7925. Both repeat the same Source plus borrowed target/range vector return. Diagnostic178 and its six reached outcomes remain distinct. Fixed LIB never started, no fixed artifact or body result exists in this failed epoch.

Adopt one private transparent borrowed-vector alias with the same two independent request/model lifetimes, used only at the two flagged return spellings. It expands to the exact existing Vec of actual request-target references and ranges, preserving all well-formedness obligations, public underlying signatures, expressions, allocations, metadata timing, callers and complete tests. No new type parameter, public carrier/method, wrapper or lint allowance is selected. The two existing signature uses justify the alias. The original author seals full before/after/expansion/inverse evidence and obtains different affected-source review before recompile. Preserve the actual failed strict epoch and all older source/runtime evidence.


## Q-S961-INT-626, remove the unconsumed recipe batch operand

Register the B3 source author's exact real-consumer census. Frozen text.rs6316 write_xml_pieces_in has ordinary convenience6299 with sources None and actual assembly28541 with map sources. Q614 already retains assembly Ruby batches in its real passive projections and supplies no batch to those plain-Vec map leases. The proposed parallel batch operand on FieldRecipeSources therefore has no actual Some consumer. Root verified the existing three-item tuple use and real outer leases at25062 and30209.

Adopt removal of ONLY that unused proposed operand, retaining the old three-item FieldRecipeSources tuple and assembly's explicit absent batch on its map lease. Preserve the real whole-buffer batch handoffs in write_ruby_field_record and emit_typed_cache_recipe, their actual outer mapped_source_record lease and explicit old copy-result completion. The emit_field_recipe convenience path does not replace that actual outer lease. No second transport, new generic/caller or hypothetical future consumer is selected. Update the sole governing caller/source/cost account, preserve partial history, and require different complete affected-source review before Cargo.


## Q-S961-INT-627, retain the real wrapper content-map operand

Register the B3 source author's second exact unused-operand census. Frozen text.rs19670 with_run_wrapper_content_in is called only by its ordinary convenience19666 and three existing tests. The newly proposed seventh tuple's Root/batch component has no actual Some caller. Actual inherited Revision at revision.rs1313 calls paragraph_content_mapped_in directly, so its real Root/slot extension remains needed. Root read both actual function paths.

Adopt removal of ONLY the speculative wrapper tuple component. Keep the original seventh content_maps operand, all four old callers and every old wrapper algorithm/result unchanged. Pass explicit None from that unsupported wrapper path to the selected mapped paragraph helper. Preserve the real inherited Revision Root/slot and existing old-result-first required-frame-binding failure for any actually required uninstrumented Ruby. This does not grant positive wrapper support or excuse silent required-row loss. No new consumer, forwarding helper, transport or generic is selected. Update the sole governing caller/cost/protection account and require different complete affected-source assessment before Cargo.

## Q-S961-INT-628, retain actual dirty-field namespace output in the envelope witness

F-X355 fixed saved179 passes check, strict Clippy, LIB build and first three envelope bodies. The fourth reaches actual dirty typed cache, conservative output parity, full paragraph envelope and declaration output, then fails its literal at lower-envelope-q625-source/fixed/document.rs:37966. Actual bytes retain explicit xmlns:w on fldSimple and the cached run. The expected literal omits both. INT adopts checking that literal against the actual existing writer and correcting only the common witness expectation if verified. Preserve actual failed179, earlier diagnostic178 and all old assertions. Later reopen/geometry assertions and fixed bodies5 through40 remain unvisited or unrun. No product correction or passing gate is inferred. Formal112 states unchanged.

## Q-S961-INT-629, distinguish XML bytes from escaped Rust source bytes

F-X355 lower-envelope-q628-source/HND.md:7 and SOURCE-PROOF.md:33 describe each canonical namespace declaration as73 XML bytes. Root measured the exact decoded fragment as71 bytes, with two fragments adding142 XML bytes. The146-byte Rust source delta includes four escape backslashes. HND.md:11 and SOURCE-PROOF.md:41 also need explicit source-versus-static-string units. INT adopts a separately retained metadata correction with exact71/142 decoded bytes and146 Rust source bytes, including both sole-plan/progress mirrors. Keep all proposed Rust images,252-byte expected XML, source inverses, original failed179 evidence and all historical packet bytes unchanged. No new source behavior or runtime credit follows. Different affected review must reach zero before installation. Formal112 states unchanged.

## Q-S961-INT-630, preserve the nonzero source pass5 result in the runtime handover

F-X355 lower-envelope-q628-run1/HND.md:23 calls both pass5 and pass6 zero assessments. Actual source pass5 recorded0 defects,0 smells and1 known Q629 metadata nit. Pass6 then reached0 defects,0 smells and0 nitpicks. INT adopts a separately retained handover-only wording correction distinguishing these actual passes. Keep the sealed197-member packet, both original reports, source, all40 actual passing bodies and all earlier failed epochs immutable. Actual execution authority follows corrected pass6. No source rerun or new product claim is required solely for this wording. Different changed assessment remains required. Formal112 states unchanged.

## Q-S961-INT-631, supply the unchanged control transport observation operand

F-X358 frozen fixed/content_control.rs:1856 still calls mapped_source_record with two operands, while fixed/text.rs:6121 requires the new third optional Ruby output batch. The different source auditor identified this concrete type mismatch. INT adopts adding only explicit None to that actual old transport caller, preserving its old byte/map/copy path and required missing-observation backstop. This extends the allowed mechanical control-file amendment beyond its one extractor adaptation, without a new producer, batch grant or helper. Register and verify the exact caller census and whole-file inverse separately. Preserve original89-member packet and all old assertions. No compiler or runtime success is claimed. Formal112 states unchanged.

## Q-S961-INT-632, access actual Arc body owners in the new Ruby controls

F-X358 fixed/document.rs:35763 directly matches a mutable BodyContent against an Arc slot, although CT_Body.content at14296 is Vec<Arc<BodyContent>>. The same new-control pattern appears at35818,35924,36018 and36054 for immutable slots. The different source auditor identified these concrete typing errors. INT adopts as_ref for immutable access and an actual ownership-checked mutable access for the real parsed slot, preserving every constructor, Field/cache/Ruby and mutation premise. Prefer a genuine unique Arc mutation when available, with its real ownership failure retained as an earlier STOP. Do not invent a BodyContent, silently introduce unsupported clone-forward authority or weaken model/identity assertions. Correct only the new helper/control patterns, with exact old-test/module protection and new-control inverses. Original89-member packet stays immutable. No compiled or executed premise is inferred. Formal112 states unchanged.

## Q-S961-INT-633, supply absent observation at the remaining byte extractors

F-X358 actual diagnostic all-target check exits101 with20 compiler-message records covering nine distinct E0061 sites, repeated for library targets. Compiler E0061 identifies borders.rs:275 and542, glossary.rs:40 and2048, paragraph_properties.rs:1457 and run_properties.rs:1606. The four into_mapped_parts calls and two glossary into_word_parts calls need the new explicit None operand. INT adopts only those six mechanical absent-batch adaptations, preserving old output/maps/results and the required-None refusal backstop. Expand the existing-file scope to these four lower modules with complete file inverses and unchanged old tests. All original source packets and failed compiler streams stay immutable. No LIB, catalogue, new executable or body ran. Root restored actual Source160 and verified all220 hashes and5567 retained actual sizes/modes. Formal112 states unchanged.

## Q-S961-INT-634, keep placeholder input collection in its existing observer domain

F-X358 actual diagnostic all-target check exits101 with20 compiler-message records covering nine distinct E0061 sites, repeated for library targets. Compiler E0061 identifies placeholder.rs:1147,1404 and4007. Its three existing returned_block_inputs calls need the new fourth optional Ruby inventory operand. INT adopts explicit None only, preserving each old returned text/raw collection and its existing domain. No new registration, clone-forward support, positive Ruby batch or producer is granted. Expand scope to this existing lower module with exact inverses and old-test protection. All original source packets and failed compiler streams stay immutable. No LIB, catalogue, new executable or body ran. Root restored actual Source160 and verified all220 hashes and5567 retained actual sizes/modes. Formal112 states unchanged.


## Q-S961-INT-635, repair the genuine cached Ruby preflight-work frontier

F-X358 actual run2 diagnostic check and LIB pass with0 compiler messages, and saved187 discovers all15 selected controls. The first direct control reaches the intended missing completed Root batch at diagnostic document.rs:35807 after the real typed read and first old writer success. The second actual control at diagnostic document.rs:35866 instead returns InvalidValue normalized result exceeds its preflight source work from source_model_document_from_read after its genuine unique Arc, Field/cache/Ruby/source and public edit premises. This earlier old writer error is not the intended missing-output-batch RED. Root stops the epoch there, preserving both streams and fresh5567 metadata/220 hashes. Remaining13 controls and every fixed gate/body remain unrun. INT adopts tracing the actual selected cached emitter, preflight context and metered work to repair their shared invariant with the smallest justified source change. Do not increase an allowance, waive metering, synthesize a source owner or suppress the old error to obtain rows. Keep old Result priority and all original tests, then require different source review and actual affected execution. Formal112 states unchanged.


## Q-S961-INT-636, distinguish actual nested caches in the nonleaf design control

F-X346 proposed NR2 at .claude/plans/F-X346-design.md:1549 gives the Child two Same insertion forms but asks Outer, Parent and Child all to have cachecachecachecache. The Child has two cache payloads, while Parent has its two direct payloads plus Child's two and Outer retains Parent's four. INT adopts requiring cachecache for Child and cachecachecachecache for Outer and Parent. This corrects the prospective setup contract, preserving all owner, duplicate, row-count and geometry assertions without weakening a runtime test. The18848-byte original proposal is retained separately with its complete exact edit and new mirror identity under .claude/scratch/F-X346-observed-nonleaf-q636-design-20261123. The revised full design still needs a different contract assessment before source preparation. No new body, source, formal status or final acceptance follows.


## Q-S961-INT-637, preserve the cached matcher snapshot chronology

The different Q635 contract pass1 reports0 defects,0 smells and1 nitpick at .claude/plans/F-X358-design.md:3671. That cost paragraph incorrectly puts register_original_fields before source_snapshot, although the actual source_snapshot lookup at frozen diagnostic text.rs:29653 occurs inside matched_cached_ruby_sources before its result and the selected changed-match registration frontier at29821. INT adopts correcting only the explanatory sentence: existing matcher/snapshot work remains before registration, which remains before cached-origin materialization and actual emitter work. The selected algorithm, old matcher errors and input policy do not move. Preserve the original29838-byte proposal and exact corrected mirror under .claude/scratch/F-X358-q637-chronology-design-20261123, then obtain a different affected contract pass. No source, runtime, eligibility or formal acceptance follows.


## Q-S961-INT-638, close accepted-final-owner coverage before selecting a public form-position outcome

F-X346 frozen observed-nonleaf-source/text.fixed.rs:14758 partitions an actual accepted revision batch, then withholds it when collect_result_revisions is false without calling unavailable. The cfgtest public-candidate coordinator at22721 still returns a model and a position Vec. Its unavailable/unproved state therefore cannot alone certify that returned positions cover every accepted final form owner. This is a remaining callable-contract gap, not a new failure of the bounded61 passing controls. INT adopts requiring an actual accepted-final-owner coverage/disposition handback before selecting a truthful complete-versus-unavailable public outcome. Do not infer completeness from a partial Vec, no metadata error or unproved equal0, and do not merely wrap the same insufficient signal in Option. Preserve declined/unconsumed/unsupported owner semantics, old Result priority and actual ownership/source/cost proof. The real Native consumer remains uninspected and B1/F355/F362 readiness stays blocked. Keep the exact public signature and additional source work unselected pending the bounded contract reconciliation and a different assessment. No new private fixture wave, source lease, provider or formal/final acceptance follows.


## Q-S961-INT-639, retain the genuine Ruby-base Field work frontier under Q635

F-X358 actual run3 control10 at diagnostic document.rs:36117 passes its real successful reader, typed parent Ruby and actual Ruby-base Field premises, then source_model_document_from_read returns Io Other normalized result exceeds its preflight source work before the output-row and temporary-sink isolation assertions. Root stops immediately with all streams and fresh5567 metadata/220 hashes retained. Remaining13 common controls, seven affected old controls and every fixed gate/body are unrun. The same epoch genuinely observes body2 physical Original range part0 96..589 and constructor-current presence, preserves those roles across the public edit, and completes that formerly failed old writer before the intended diagnostic missing batch. This qualifies that reached prerequisite only, not the shared registration contract or full B3. INT adopts reassessing Q635's shared selected-input invariant and actual Ruby-base Field producer/registry roles before another repair. Keep this as an additional observed frontier linked to Q635, without presuming an independent root cause, widening an allowance, waiving a debit, inventing a registry/source role or weakening the original fixture. Trace required legitimate input and old Result/copy order, retaining absent-role refusal and any actual unsupported setup as explicit. Different contract/source assessment and genuine execution remain required. Formal112 states unchanged.


## Q-S961-INT-640, qualify the actual old Ruby event-control owner setup

F-X358 Q639 actual run4 clean package check and LIB have0 compiler messages, and saved191 discovers1428 tests. All28 common controls ran to their actual expected diagnostic frontiers or passes. Case10 now observes its own physical Original part0 range322..537 and constructor-current presence and completes its old writer before the intended missing Root batch. The new source-only parent, genuine repeated second write, absent-role factory refusal and natural-exhaustion old-Io-first controls pass. These are finite prerequisites, not fixed B3 acceptance.

Seven affected old controls pass. The eighth, text::tests::parent_field_event_builders_guard_actual_ruby_sdt_and_retained_font_attributes, stops at retained diagnostic text.rs:42004 with Ruby owner before its intended event/meter assertions. Root stops the epoch immediately, leaving old controls9-11 and every fixed gate/body unrun. INT adopts tracing the real parent_field_descendant_paragraph Ruby shape and every affected old consumer before selecting the smallest genuine setup amendment. Preserve the entire original control, event/refusal/no-mutation assertions, actual parser/model owner and work policy. Do not assign a private enum, fabricate an input role, widen an allowance or count the setup panic as a production-behavior regression. Root retains all original streams/source and requires a different contract/source assessment before application. Formal112 states remain unchanged. NextQ641.


## Q-S961-INT-641, preserve conditional order while clearing fixed Clippy collapsible-if findings

F-X358 actual Q640 run5 fixed package check passes0 with0 compiler messages. Strict all-target Clippy then exits101 before fixed LIB. It reports collapsible_if at retained fixed text.rs:3920,4341,27641. INT adopts the smallest equivalent conditional syntax, preserving pattern borrow scopes, lazy predicate and iterator side-effect order and projection completion conditions. No lint allowance or behavioral waiver. Different contract/source assessment and actual affected checks remain required.

## Q-S961-INT-642, retain final mutable-option ownership while clearing needless dereferences

The same actual strict Clippy stop reports needless_option_as_deref at retained fixed text.rs:5804,5846. INT adopts using the actual final-use Option owner only after tracing every borrow and downstream use, preserving lease binding, lifetime, error and copy order. Remove newly unnecessary mutability only when compiler-valid. Do not extend a loan or change runtime work to satisfy the lint. Different contract/source assessment and actual checks remain required.

## Q-S961-INT-643, name the repeated concrete Word-map tuple without coupling lifetimes

The same actual strict Clippy stop reports type_complexity at retained fixed text.rs:30675,32153. INT adopts inspecting the existing concrete owner and two actual signatures and selecting the smallest private type spelling that removes duplication while preserving every independent reference lifetime, mutability, optional observation output and borrow/move behavior. Any private alias must be justified by those two current consumers. No new public API, module, trait, allocation, wrapper or speculative abstraction. Different contract/source assessment and actual compilation remain required.

## Q-S961-INT-644, preserve the old error witness while clearing err-expect

The same actual strict Clippy stop reports err_expect at retained fixed document.rs:36041. INT adopts preserving the identical genuine old-error assertion and panic message using the existing Result and actual Ok-type constraints. Do not add Debug or change a public type merely to follow a lint suggestion, and do not manufacture or weaken an error witness. Every substantive common-body assertion and fixture remains unchanged. Different contract/source assessment and actual affected execution remain required.

These four findings cover eight unique sites. Actual15 compiler-message events include repeated library/test diagnostics, rather than15 distinct findings. Root stops this epoch with original diagnostic/fixed source and streams retained. Diagnostic saved192 discovers1428 tests and the amended old8 plus old9-11 all actually pass. Unchanged run4 common28 and old1-7 have explicitly bounded reuse, not a new diagnostic GREEN. Fixed check passes, strict Clippy fails, fixed LIB/catalogue/bodies remain unrun and saved193 remains unused. No formal112 state, integration, baseline, version, commit, remote or final acceptance changes. NextQ645.


## Q-S961-INT-645, retain the actual changed-cache correspondence frontier

F-X358 actual run6 reviewed fixed source passes package check, strict all-target Clippy and LIB, each0 with0 compiler messages. Saved193 discovers1428 tests and all39 requested names. The first fixed direct-birth/repeated-root control fully passes. The second actual fixed control, fx358_b3_real_dirty_field_reaches_temporary_cached_ruby_output, observes its own physical Original part0 range96..589 and constructor-current presence, then returns InvalidValue Ruby observation correspondence unavailable at retained document.rs:35899 before its expected observation/output assertions. Root stops immediately. Common3-28 and all11 old fixed controls remain unrun at this source.

INT adopts tracing the real changed-cache temporary producer, map/projection/copy and final correspondence failure owner across every actual shared publisher before selecting a repair. Preserve the original fixture, public edit, actual role premises and all output/isolation assertions. Do not guess an input funding cause from this distinct correspondence error, add an allowance or source role, manufacture a frame or waive metadata failure. The panic label alone does not independently prove every old copy frontier or exact failure setter. Retain the precise actual source/result/streams and prove those stages from the real call path. Different contract/source assessment and genuine affected execution remain required. This actual finite direct control pass is not full B3, funding/provider or formal/final acceptance. Formal112 states remain unchanged. NextQ646.


## Q-S961-INT-646, state the temporary trace ledger coordinate units

The different Q645 source pass1 reports0 defects,0 smells and1 nitpick at retained SOURCE-PROOF.md:9 and INSERTION-LEDGER.json:10. The ledger offsets index decoded Unicode text, while insertion byte lengths and SHA-256 cover UTF-8 encoding. At the first text insertion, offset140287 corresponds to140289 encoded prefix bytes. Direct byte slicing is therefore an invalid interpretation. Actual Rust source, all65 insertion/removal equations and every test module/control verify under Unicode text indexing. No Rust source defect or execution is established.

INT adopts explicitly naming Unicode text offset/removal coordinates, UTF-8 byte-length/hash fields and decoded inserted-text length for removals. Preserve every source image, all65 entries and original Source193/run6 evidence unchanged. Create a sealed metadata-only successor rather than changing the ended packet, then obtain a different affected source reassessment closing this nit before actual application. No trace application, new artifact or product repair is authorized by this documentation correction. NextQ647.


## Q-S961-INT-647, select genuine test access for the shared publication handoff

Different contract pass1 at .claude/reviews/F-X358-q645-publication-root-handoff-contract-pass-1.md reports1 defect,0 smells and0 nitpicks. PROPOSAL.md:113 to121 requires four genuine controls across private document provider state and private text transport helpers and receipt fields, without a selected callable access path. Frozen document.rs:6403,6715,6718,7226,7252 and text.rs:3503,3504,35996 establish the incompatible sibling-module boundaries. This is a design contract gap, not a compiled failure.

INT adopts selecting exact existing-module placement and the smallest explicit test-only access contract, with real arguments, ownership, lifetimes, provider lease duration and allowed assertions. Preserve all four genuine obligations and old controls. No synthetic Root, map, source role, batch span, revived lease or manual writer-target assignment qualifies. Record every necessary private helper/access amendment before independent contract reassessment. No source preparation or application until that contract reaches0 defects,0 smells and0 nitpicks. The normal revision author is cached_origin_contract. Formal112 states and all final gates remain unchanged. NextQ648.


## Q-S961-INT-648, correct the run7 adoption prose delimiter

Actual scripts/prose_check.py reports one prose semicolon in .claude/plans/F-X358-design.md:4125 in the INT run7 finite adoption paragraph. INT adopts replacing that delimiter with a full stop in both sole F358 mirrors. Evidence, source, assertions and acceptance scope remain unchanged. The ended runtime packet is immutable. Rerun prose and diff checks. No formal status change. NextQ649.


## Q-S961-INT-649, correct the private coverage proposal prose delimiters

Actual scripts/prose_check.py reports two prose semicolons in the newly mirrored F346 owner disposition proposal at .claude/plans/F-X346-design.md:1897 and1901. INT adopts full stops and sentence capitalization in both sole mirrors. The exact punctuation-only successor is .claude/scratch/F-X346-q649-owner-disposition-prose-20261123. Original ended author evidence remains unchanged. The active different contract assessment must include this metadata-only successor. No source, behavior, acceptance or formal status changes. NextQ650.


## Q-S961-INT-650, preserve whole-range selection while clearing the slice lint

Actual run9 diagnostic package check passes0 with0 compiler messages. Strict all-target Clippy stops101 with four compiler-message events repeating two unique single_range_in_vec_init sites at actual diagnostic text.rs:35984 and36093. Both selected operands intentionally contain one complete Range, matching the existing selected slice contract. The automated collection suggestion would change the element type and allocate, so it is not the INT recommendation.

INT adopts replacing only those two one-range array borrows in each retained phase with std::slice::from_ref on the same temporary Range. Preserve start/end values, source interval, call/copy/Result order, ownership and independent lifetimes, with no allocation, collected indices, lint allowance or assertion change. Prepare a sealed two-phase source successor, then obtain different affected source assessment before actual application. Original ended80-member packet and actual failed streams remain immutable. No LIB, saved196, catalogue or body ran. Formal112 states and all final gates remain unchanged. NextQ651.


## Q-S961-INT-651, bind the positive publication-plan premise to its real producer

Actual run9 corrected diagnostic check, strict Clippy and LIB pass0 with0 compiler messages. Saved196 discovers1432 unique tests and all43 required names. Original common2 reaches its expected external correspondence failure at document.rs:35962 after its genuine role premises. The new two-equal-Ruby positive control instead panics at text.rs:59441 before either actual writer: its assertion that published_field_root_plan on the original Field raw source adds bytes is false. Actual added bytes are zero. This is an unexpected fixture/contract premise, not intended handoff RED or a product GREEN. No later positive callback, no-op2, partial3, I/O4 or fixed body ran.

INT adopts tracing the actual original-reader namespace closure, changed cached producer raw/map and publication-plan input, then selecting a genuine witness at the correct producer boundary. Preserve the two distinct source-born occurrences, actual public edits, both real writers, full row/XML/content/role assertions and namespace behavior obligations. Do not simply drop or weaken the failed prerequisite, infer a current temporary plan from original bytes, rerun a producer to renew work, assign a map/Root/target/source role or add an allowance. If the actual supported route is a no-op plan, state that finite behavior distinctly and select separate genuine inserted-closure coverage before claiming the positive requirement. Retain all source/evidence and obtain a different contract assessment before any new source preparation/application. Formal112 states, provider/funding and final gates remain unchanged. NextQ652.


## Q-S961-INT-652, distinguish base and actual compiler rosters in the saved196 recipe

The normal run9 evidence author found that Root's saved196 reconstruction recipe inherited the Source160 actual_Rust_Cargo_files220 rows while appending the correct13 overrides. Twelve lower rows therefore differ from the real corrected diagnostic guard despite the original base-plus-overrides equation being exact. This is a metadata field defect, not a changed source, binary or command result.

INT adopts an immutable recipe successor Q650-DIAGNOSTIC-RECONSTRUCTION-Q652.json. Preserve the inherited220 rows under base_Rust_Cargo_files, store the actual guarded220 rows under actual_Rust_Cargo_files, and prove the original signed engine plus12 image overrides reproduce that exact roster. Preserve all override, archive, source and saved196 identities and the original recipe unchanged. The different pending runtime assessment must consume both original and successor. No compiler/body rerun or formal status change follows. NextQ653.


## Q-S961-INT-653, select genuine current inserted-closure coverage separately

Actual run10 Q651 diagnostic check, strict Clippy and LIB pass0 with0 compiler messages. Saved197 discovers1432 unique tests and all43 required names. Only new positive1 executes and stops101 at text.rs:59470, the actual current-plan strict-positive predicate. Exactly-one selected plan and ordinary-consumer mode assertions have passed. The combined raw-length/root-count/added-byte tuple is not printed, so no exact component values are invented. The later ordinary row expect at59475, all row/XML tails and second final callback remain unvisited. This is an unexpected setup frontier, not intended handoff RED or insertion qualification.

INT adopts selecting a genuine supported inserted-closure route at the actual producer boundary, separately from any finite no-op route of this fixture. Preserve the actual plan witness and all two-occurrence, public-edit, row/XML/content/role obligations. Do not relabel the failed predicate as inserted coverage, remove a required positive, fabricate a namespace/map/span/Root/target, renew producer input or add an allowance. Use exact retained source and actual failure to choose any necessary fixture/contract refinement, with different contract/source assessment before changes. Original source197 and streams remain immutable. NextQ654.

INT separately selects a bounded run11 against the already independently reviewed Q651 fixed images: fresh check/strict Clippy/LIB/own catalogue, then original common2 first and the other original28 common plus11 old controls,39 total, stopping on the first unexpected outcome. These unchanged controls have their own existing contract and do not depend on qualifying new positive1. This schedules execution only, with no new source algorithm or weakened fixture. The four new controls, inserted-closure positive, full B3, provider/funding and all formal/final gates remain open. No dependency or F358 approval follows finite original-control results.


## Q-S961-INT-654, cite the actual splitter replacement splice

Different F346 splitter retention contract pass1 reports0 defects,0 smells and1 nitpick at original PROPOSAL.md:12. T17406 is the preceding closing brace, while the actual frozen runs.splice is T17407. INT adopts that exact one-anchor correction in both sole mirrors and a sealed citation-only successor F-X346-q654-splitter-citation-20261123. Original ended evidence remains immutable. A different affected reassessment must close the nit before bounded contract adoption. No source, retention policy, test or formal status change. NextQ655.


## Q-S961-INT-655, produce a genuinely complete record for the no-op control

Actual run12 uses unchanged saved fixed198 and its applicable clean build/catalogue. Only no-op2 runs and fails101 at text.rs:59559 because plan.roots.is_empty is false. The preceding genuine direct birth, actual output batch and row checks have executed, but the no-op helper and transfer assertions remain unvisited. Partial3 and I/O4 did not run in this campaign. This is a fixture namespace prerequisite failure, not a no-op handoff result.

INT adopts selecting an existing substantive Source record producer that genuinely supplies its own complete root when no inherited context exists. Investigate the real paragraph-content producer and its normal Source-run namespace policy, preserving actual read/provider, Source identity, map/batch, work and local limits. Require the actual resulting zero-added/empty plan, same borrowed allocation and unchanged original batch sink/length/complete-row ranges. Do not hand-wrap XML, insert a namespace in fixture bytes, assign metadata or suppress the failed predicate. Any change from whole-buffer Ruby geometry to a genuine enclosing record must retain independent complete-row geometry and exact before/after range identity. Different contract/source assessment precedes any source change. Original198 source/streams remain immutable. No formal or full B3 claim. NextQ656.


## Q-S961-INT-656, supply an actual consumer emission without activating Field inputs

Different Q653 contract pass1 reports1 defect,0 smells and0 nitpicks at PROPOSAL.md:25,39,73,77. The selected fieldless bridge retains field_output_metric false, so its ordinary producer emission selection is None. Materialized row observation requires emission.word_capture, while final transport requires a concrete FieldXmlEmission reference. That source-visible provider hole cannot be deferred as an unrun fixture premise.

INT adopts separating the unchanged producer emission policy from concrete consumer emission. Trace the existing work.field_xml_emission getter, whose actual enabled flag stays false and actual capture is cloned from the live work. Prove the real capture/domain, disabled reservation result and actual copy/local-limit work behavior before selecting it for each consumer. Preserve absence of Field activation, ordinary producer selection and every old Result. No forced flag, private header/Root assignment, new allowance or invented parent-Field role. Retain original31-member proposal and review unchanged, prepare a bounded contract revision and obtain a different reassessment before source preparation. NextQ657.


## Q-S961-INT-657, correct canonical normalization retention anchors

Normal F346 canonical-child design author reports two citation errors in the sealed proposal table at `.claude/scratch/F-X346-b2-canonical-child-retention-design-20261123/PROPOSAL.md:19`. Root verified the exact frozen excerpt. Actual owner.paragraph assignment is T6889 and register_result is T6894, replacing T6886 and T6888. INT adopts only those two anchor corrections in a sealed successor `.claude/scratch/F-X346-q657-canonical-citation-20261123`. Original evidence remains immutable. Different contract assessment is required before bounded adoption. No source, retention policy, test or formal status change. NextQ658.


## Q-S961-INT-658, correct canonical retained child storage anchors

Different F346 canonical-child contract pass1 reports0 defects,0 smells and1 nitpick at `.claude/scratch/F-X346-q657-canonical-citation-20261123/PROPOSAL.md:20` and line21. Root verified actual OrderedFieldResult storage at T11851-11855 and actual retained comment/runs assignments at T11926-11927. INT adopts those two citation corrections in a sealed successor `.claude/scratch/F-X346-q658-canonical-citation-20261123`. Original ended evidence remains immutable. Different affected reassessment remains required before clean bounded adoption. No source, signature, retention policy, tests or formal status change. NextQ659.


## Q-S961-INT-659, carry simple child Pending through the real parent observer

Normal producer-domain design identifies an output-only ownership interface gap at `.claude/scratch/F-X346-b2-producer-domain-partition-design-20261123/PROPOSAL.md:93`. The proposed Option of staged LegacyOwnerDisposition supplies no parent observer, first-Pending channel or sound parent-arena import. A child Pending can otherwise be lost when later old syntax returns None. A child-local arena handle or flattened batch cannot substitute for the actual canonical child-slot lineage.

INT recommends the concrete private LegacySimpleFieldReadOutput context carrying the real parent observer, moved actual capture birth and staged owner output at unchanged five/six/six operand counts. Preserve the first Pending even on None, old registry errors first and actual wrapper staging. Keep nonzero canonical geometry unavailable until its exact cache-child slot/arena handoff and outer capture parity are proved. Different bounded contract assessment precedes adoption of this revision. No source lease, fixture wave, status change or complete coverage claim. NextQ660.


## Q-S961-INT-660, select a genuine cached insertion fixture and actual helper witness

Normal cached insertion design identifies a producer and witness contract mismatch at `.claude/scratch/F-X358-q653-cached-insertion-design-20261123/PROPOSAL.md:17`. Canonical Word alone does not force closure in the old Publication destination. The existing Q651 witness stores run only in that wrapper, so a genuine Source paragraph producer with direct substantive consumers would leave its count zero. Actual run10 tuple components were unprinted and remain unspecified.

INT recommends an exact declared successor to the existing cached test producer/setup using one genuine cached Source paragraph record per actual consumer, with actual inherited scope and unchanged live read, public edit, literal, Cached registrations, strict positivity, whole rows, real copy, retirement and old Result checks. Relocate only the two test-only witness stores to the actual substantive materialized and final helper entrypoints. Keep reset/consume/count1 and actual strict plan scalars, with the bool explicitly identifying actual helper identity. No favorable fixture tuple, private target, allowance or product algorithm change.

Positive final-validation dispatch insertion remains a separate OPEN acceptance row, with no credit inferred from helper success or old test names. All other1198 attributes and bodies remain protected. Different contract and affected-source assessments precede any application. No source lease or formal status change. NextQ661.


## Q-S961-INT-661, consume the actual helper witness before propagating errors

Different cached-source pass1 reports1 defect,0 smells and0 nitpicks at `.claude/scratch/F-X358-q653-q660-cached-source-20261123/fixed/text.rs:59557` and line59732. Both callbacks propagate an actual helper error before the witness replace-zero operation, unlike the adopted held-Result then consume then propagate contract. The diagnostic module has the same issue. No runtime failure or changed product result is claimed.

INT adopts retaining each actual helper Result, consuming/resetting its witness unconditionally, then propagating that same Result before metadata assertions or later ordinary copying. Ordinary witness assertions still wait for the actual destination-copy Result. Preserve the original packet and report unchanged, prepare a minimal two-callback retained successor and obtain a different affected-source pass2 before application. All other source/taps/test predicates remain protected. No source application, runtime or formal status change. NextQ662.


## Q-S961-INT-662, hand the genuine observed output through the final serializer

Normal actual-dispatch design identifies the concrete output gap at `.claude/scratch/F-X358-final-validation-dispatch-design-20261123/PROPOSAL.md:35`. Existing final_word_source creates a fresh model output without Ruby observation and extracts with no batch slot, even though a genuine live-read caller can already supply its observed output. Actual dispatch and sink writer leases are distinct and both remain necessary.

INT recommends the bounded four-input substantive final_word_source candidate taking the actual owned output and optional real batch destination, preserving its real dual leases, cap/work policy and old Result order. Ordinary callers retain the same original factory. Full caller census and declared test-signature adaptation remain source gates. Positive Publication fixture and actual dispatch scalar evidence remain unresolved. Different bounded assessment precedes any signature/source exception. Q660/Q661 source scope is unchanged. No source lease or acceptance. NextQ663.

## Q-S961-INT-663, establish the prepared-format caller's same-read Ruby provider

Normal dispatch design identifies a separate provider gap at `.claude/scratch/F-X358-final-validation-dispatch-design-20261123/PROPOSAL.md:78`. The actual D9017 prepared-format caller registers original Fields but does not perform the successful returned-read Ruby pairing, current-model retention and bind/output lifecycle supplied by the genuine test bridge. Field registration alone cannot supply that missing relationship.

INT recommends a separate concrete same-read provider and actual transformation-retention contract before final serialization. Collect genuine read facts, prove selected current-model survival and bind exactly once through the real provider. Preserve every old parser, kernel, registry and admission Result. No Root flag, model clone or equality substitutes for the join. Representation and full call contract remain unresolved, with different review required. No change is folded into the current cached helper source. NextQ664.

## Q-S961-INT-664, preserve final Ruby batches through prepared return and namespace closure

Normal dispatch design identifies the returned sidecar gap at `.claude/scratch/F-X358-final-validation-dispatch-design-20261123/PROPOSAL.md:82`. The actual prepared return sets ruby_observation None at D9034 and close_source_namespaces rebuilds it as None at D8428, including the genuine zero-added bytes move. A final serializer output slot alone would not qualify that production path.

INT recommends an owned whole-row batch handoff through the actual ScopedWordSource and zero/positive namespace-closure boundaries. Require same source identity, exact no-op receipt transfer or qualified whole-row transport and retirement after actual old copy success. Keep map/text/admission/reservation/error ordering and all real costs. Full concrete provider/closure representation and different assessment remain required. No implementation, runtime, full B3/provider/funding or formal/final credit is granted. NextQ665.


## Q-S961-INT-665, ground cached fixture work policy in the actual ingress

Actual run16 uses reviewed diagnostic saved201 after clean check, strict Clippy and LIB gates with zero compiler messages and its own1433 catalogue exactly matching saved200. The one cached body exits101 at `.claude/scratch/F-X358-q661-witness-consume-source-20261123/diagnostic/text.rs:59482` because assert work.field_output_metric fails. The actual flag is false. Source production, actual row batch, positive plan, helper witness, copies and both ownership consumers remain unvisited. No diagnostic ownership RED or fixed result is claimed.

INT adopts a separate design/factual reassessment of the bridge's real frozen Field ingress and register_model_fields activation, retaining the actual ordinary producer/consumer policy. Establish whether the genuine Source-only path is correctly disabled or a stronger real provider is required. Do not assign a flag, invent ingress, create an allowance or silently weaken strict positive-plan, Cached role, whole-row, copy and retirement predicates. Any corrected mode and lost enabled-reservation coverage must be explicit, with enabled/provider/funding obligations kept open. Different contract and affected-source assessments precede any source successor. Historical201 and the first STOP remain immutable. NextQ666.


## Q-S961-INT-666, disclose metadata-only executable size observations accurately

The normal evidence author reported a directory inventory that called stat on saved executables to list sizes, while identity evidence still came only from Root saved receipts. The sealed combined run14/run15 HND at `.claude/scratch/F-X358-q655-q656-run14-evidence-20261123/HND.md:33` and run16 HND at `.claude/scratch/F-X358-q665-run16-evidence-20261123/HND.md:29` overstate that no stat occurred. The current unsealed run17 handover has the same disclosed metadata-only touch. No binary contents were read, copied, hashed, executed or disassembled by that normal author.

INT adopts a separate bounded wording-correction packet, retaining all original sealed evidence unchanged. Pin the affected claims, disclose exact metadata observation and Root-only identity basis, correct the unsealed handover and obtain a different assessment. Actual command outcomes, Root hashes and source/runtime qualification are not rerun or enlarged by this correction. No product or formal status change. NextQ667.


## Q-S961-INT-667, keep generic coverage debt out of historical geometry storage

Normal consolidated source-contract design identifies a conflict at `.claude/scratch/F-X346-b2-source-contract-closure-design-20261123/PROPOSAL.md:25`. Earlier unimplemented generic debt transport widened original node children and retained storage, while the selected historical positions contract preserves original element widths, layout and allocation requests. Optional requests cannot change a Rust element type.

INT recommends explicitly superseding that storage direction with dedicated coverage-only candidate/container debt beside the actual owner transaction. Keep original node/child/revision/model storage and historical paths exact. Missing typed output stays unavailable and debt follows actual accepted retention without false nodes, clone-time publication or clearing accepted true bits. Different bounded assessment precedes source selection. No source lease. NextQ668.

## Q-S961-INT-668, share one observation budget before scans and allocation requests

Normal consolidation identifies the unaccounted observation work channel at `.claude/scratch/F-X346-b2-source-contract-closure-design-20261123/PROPOSAL.md:131`. Existing source/namespace envelopes do not debit new registry scans, piece composition, growth and final ordering. The raw birth collector also begins growth before a caller could charge afterward.

INT recommends one caller-owned work/requested-byte/exhaustion ledger borrowed through actual observing read, factory, projection and accounted core capture channels. Charge before actual work/growth, never recreate or refund per child. Preserve the old core API and historical None behavior. Budget exhaustion makes coverage unavailable after old success, while actual Allocation/Size remains first Pending and old semantic errors win. The core channel uses primitives and existing core types only. Numeric provenance, full caller/export union and source/runtime proof remain gates. NextQ669.

## Q-S961-INT-669, retain a genuine once-produced observation admission receipt

Normal consolidation identifies the missing initial balance producer at `.claude/scratch/F-X346-b2-source-contract-closure-design-20261123/PROPOSAL.md:185`. Original capture planning computes work facts and admission checks them, but only constructors escape. AdmittedWordSource exposes no observation receipt. Child length, namespace constants or checked output envelopes cannot silently become new observation credit.

INT recommends extending the same substantive original planning/admission pass with one private finite observation allowance receipt under an explicit reviewed limit policy. Keep metadata arithmetic failure separate until old semantic success. Move that receipt once into the shared budget and borrow it through every nested helper, with no second admission or model scan. The numeric producer/ownership/error contract remains unresolved and requires a separate concrete design and different assessment before any source lease. NextQ670.

## Q-S961-INT-670, retain namespace-transport failure after the observing root expires

The Q664 normal trace identifies a distinct lifetime boundary. DirectRubyOutputBatch retains only a Weak observing root at `.claude/scratch/F-X358-q662-caller-census-20261123/crates__rdocx-oxml__src__text.rs:3506`. A model source producer completes its local Ruby scope before returning the source at `.claude/scratch/F-X358-q662-caller-census-20261123/crates__rdocx-oxml__src__document.rs:7698`. A later closure can therefore receive real batch rows after that root expires. The current remap failure path signals only through the Weak root and clears spans at the matching text image:3911. Reusing it after return could lose a correspondence failure as an empty sidecar.

INT adopts an explicit post-return failure and ownership contract within the Q664 design. Preserve the actual batch on a genuine zero-byte move. Positive transport must retain a real failure independently when no live root can receive it, preserve old semantic Result priority and never manufacture a new root or complete-zero credit. Select concrete result/sidecar representation and live versus expired provider completion behavior, then obtain different assessment before source selection. No runtime or formal status change follows. NextQ671.

## Q-S961-INT-671, qualify the real changed-Field producer before the positive fixture

The earlier conditional modeled-font recipe selected a sole Ruby raise edit, but the existing unchanged Field fast path precedes cached emission at `.claude/scratch/F-X358-q662-caller-census-20261123/crates__rdocx-oxml__src__text.rs:27436`. The existing discriminating test at the matching document image:35972 proves a property-only edit with no dirty change replays original raise6 and produces no Ruby observation. The earlier recipe's regenerated-current premise is therefore not established by that mutation set. Its clean bounded review and immutable packet do not override this concrete branch.

INT adopts a separate revised producer contract using a genuine supported changed-Field edit alongside the public Ruby raise edit, with the actual dirtySome(true) route explicitly disclosed. Preserve the existing property-only raw-replay control. Reconcile the input, original0/currentpositive predicates, same-read identities, real budget, whole Cached rows and dispatch criteria under that actual producer. No hidden flag, raw namespace edit, origin grant or favorable allowance is permitted. Obtain different assessment of the revised recipe before fixture or source authorization. Earlier sealed evidence remains unchanged. No runtime or formal status change follows. NextQ672.

## Q-S961-INT-672, disclose the additional frozen Ruby read extent accurately

The Q663 normal author reported that an initial defining-type lookup printed frozen Ruby lines250 to400, including neighboring property-reader definitions at `.claude/scratch/F-X358-b3-lower-q645-q647-product-source-20261123/fixed/ruby.rs:315` through390 beyond the requested retention-defining extent. The same author account also includes neighboring content-control lines2404 to2422 printed with a requested removal-method extent, including an unneeded prefix helper and reader start at `.claude/scratch/F-X358-b3-lower-q645-q647-product-source-20261123/fixed/content_control.rs:2404`. These are contemporaneous author read accounts, not reconstructed tool telemetry. No external helper, actual tree, archive, executable or runtime was accessed, and the neighboring definitions are not used as retention evidence.

INT adopts an explicit finite read-extent disclosure in the still-unsealed Q663 packet. Pin the exact frozen file identity, distinguish admitted reads from evidence relied upon and state the source of the account. Limit further inspection to the authorized defining methods. The different Q663 assessment must consume that disclosure without granting new callee or product authority. No sealed artifact is rewritten, no product case is rerun and no formal status changes. NextQ673.

## Q-S961-INT-673, bind prepared Text and raw inputs to the actual terminal model

Different Q663 contract pass1 reports D1 at `.claude/reviews/F-X358-q663-prepared-provider-contract-pass-1.md:15`. The bounded proposal collects Text/raw operands from the displaced frozen paragraph at `.claude/scratch/F-X358-q663-prepared-provider-design-20261123/PROPOSAL.md:99`, while the actual installed candidate is a clone. The factory keys the supplied Text and raw allocations at the current fixed text image:5795 and5804, and actual Text serialization looks up the terminal object at4558. Proving terminal Ruby association alone does not join ordinary sibling Text or cloned raw storage.

INT adopts the review recommendation. Select actual producer-backed terminal Text/raw association, including split, replacement, raw clone and genuine retirement rules before binding the bounded provider. Equal values, source bytes, Ruby facts or moving the paragraph are not identity proof. If a domain cannot be proved, include it explicitly in unavailable provider state and retain the one old unobserved write with deferred metadata failure, without claiming that acceptance complete. Preserve old errors and work/input policy. Keep sealed52 and pass1 unchanged, prepare a fresh normal revision and obtain a different affected contract pass before source preparation. NextQ674.

## Q-S961-INT-674, satisfy strict Clippy in the new namespace live test

Actual namespace run20 check exited0 with zero compiler messages, then strict Clippy exited101 with one clippy::err_expect diagnostic at `.claude/scratch/F-X358-q664-namespace-run20-20261123/NAMESPACE-RED-CLIPPY.stdout.jsonl:32`, citing actual text.rs60444. The new live-provider test calls err().expect on the bridge Result whose success type is unit. This is the first unexpected gate. LIB, catalogue and all bodies remain unrun, with no saved205 allocation or namespace RED credit.

INT adopts Clippy's exact expect_err spelling for that one new test statement in fixed, diagnostic and namespace-red. Preserve every production byte, test predicate, original acknowledgment difference and old1198 attributes. Prepare a fresh retained correction and different affected-source assessment before actual application. Keep the original70-member packet and stopped run20 evidence immutable. Then rerun only the affected source gates and continue finite qualification. NextQ675.

## Q-S961-INT-675, preserve the domain-dependent internal bookmark start

Different F346 parent-domain contract pass1 reports D1 at `.claude/reviews/F-X346-b2-parent-bookmark-domain-contract-pass-1.md:15`. The proposed wrapper-gap monotonic shortcut at `.claude/scratch/F-X346-b2-parent-bookmark-domain-design-20261123/PROPOSAL.md:97` omits the actual internal-start exception. The frozen selector requires full ID and end evidence inside legacy_form_own_bookmark_start at text.rs17639 and17654, then skips external whitespace gaps when that internal start matches at17766 and17786. A real parent endpoint can repair locally missing ID/end evidence, so local Ambiguous alone does not establish the widened result. This is static contract analysis, not an executed counterexample.

INT adopts the review recommendation. Distinguish intrinsic irreversible rejection from domain-dependent ID/end/internal rejection in the actual same-completion witness. Resolve pure metadata predicates only with genuine complete intrinsic witnesses and the complete requested parent domain. Otherwise return coverage None, preserving the original selector and one semantic parse. Restrict wrapper-gap monotonicity to proved non-internal cases. Add a local start, missing local end and actual parent endpoint discriminator. Keep the sealed36 packet and pass1 unchanged, obtain a fresh affected revision and different pass2 before source selection. Full B2 and formal/final gates remain open. NextQ676.

## Q-S961-INT-676, name the new dispatch witness tuple for strict Clippy

Actual Q671 diagnostic run23 check exited0 with zero compiler messages, then strict Clippy exited101 with two events for the same clippy::type_complexity cause at `.claude/scratch/F-X358-q671-positive-dispatch-run23-20261123/DIAGNOSTIC-CLIPPY.stdout.jsonl:32` and33, citing text.rs2561. The new test-only Cell spells the nine-field tuple inline. LIB, saved207, catalogue and the new body remain unrun. This is the first unexpected gate, not ownership RED.

INT adopts one private cfg(test) type alias for that exact tuple and uses it in the Cell declaration in fixed and diagnostic retained images. Preserve every scalar field, zero value, actual caller observation, all test predicates and the original three acknowledgment differences. Add no lint suppression, new state, public API or model wrapper. Keep the sealed32 source packet and stopped run23 unchanged. Obtain a different affected-source pass2 before actual application, then rerun only the affected gates and continue finite qualification. No formal status change. NextQ677.

## Q-S961-INT-677, assert the actual modeled Ruby false spelling

Corrected Q671 run24 passed all three Cargo gates with zero compiler messages, saved207 and its own1443-name catalogue preserving the previous1442 names. Its one exact body exited101 at `.claude/scratch/F-X358-q671-positive-dispatch-run24-20261123/DIAGNOSTIC207-CASE1.stderr:2`, citing diagnostic text.rs60577: the new test expected two literal dirty val0 children and found zero. Earlier old serializer success, map length, actual input activation and two raise8 spellings passed by source order. Later namespace, positive-dispatch and ownership assertions were unvisited. This is not ownership RED.

The actual modeled Ruby writer emits false for Some(false) at `.claude/scratch/F-X358-b3-lower-q645-q647-product-source-20261123/fixed/ruby.rs:278`. The original imported fixture uses0, which parses to the same false value. The run observed only absence of the literal0, not independently printed actual false output. INT adopts the writer-backed exact false expectation and adds an actual current Ruby properties dirty Some(false) prerequisite. Preserve all other predicates, actual producer, tuple witness and original three phase acknowledgments. No product writer or baseline change is selected. Keep source32/Q676/run24/saved207 immutable, prepare a fresh retained correction and obtain different affected-source pass3 before applying it. Then rerun affected gates and the new case only. NextQ678.

## Q-S961-INT-678, qualify the actual Publication fragment observer frame

Actual corrected Q671 run25 passed all three Cargo gates with zero compiler messages, saved208 and its own1443-name catalogue exact against207. The exact body exited101 at `.claude/scratch/F-X358-q671-positive-dispatch-run25-20261123/DIAGNOSTIC208-CASE1.stderr:2`, citing diagnostic text.rs60598: the new XML observer did not resolve a Start/Empty event to Word. Earlier model dirty Some(false), old serializer success, actual input activation, two raise8 and two normalized false children plus content checks passed by source order. No failing event name or actual binding was printed. Later QName, positive dispatch and ownership checks were unvisited. This is not ownership RED.

INT adopts separate finite diagnosis of the observer against the actual Publication fragment frame before another source correction. The callback explicitly constructs its actual Publication scope with canonical w, while its NsReader currently starts on bare returned fragment bytes at text.rs60584. Determine the genuine inherited frame and exact event/coordinate semantics from the frozen ordinary writer and observer paths. Preserve product bytes, original input, all namespace/whole-row/positive/ownership predicates and q destination exclusion. Do not supply q or a favorable generated binding, hand-edit output, turn missing namespace proof into success or infer unprinted event details. If observer framing is proved to be the cause, select a concrete independently reviewed context-aware observer with exact original-byte offsets. Otherwise identify the real producer defect.

Escalate this repeated fixture qualification frontier to a separate normal diagnosis and different contract assessment before source selection, preserving source32, Q676, Q677 and failed207/208. Root keeps actual source frozen with no writer reassignment until the ended run is checkpointed. Q671 positive/funding/provider and all final gates remain open. No formal status change. NextQ679.

## Q-S961-INT-679, preserve old format success when observation is unsupported

The retained Q663 source feasibility check found a concrete conflict before any source image changed. The protected `scoped_format_paragraph_unchanged_field_retains_actual_word_source` at `.claude/scratch/F-X358-q664-namespace-closure-source-20261123/fixed/document.rs:28961` requires successful format_paragraph at28974 for its unchanged typed fldSimple, preserving actual Word input. The adopted bounded proposal at `.claude/scratch/F-X358-q663-q673-terminal-inputs-design-20261123/PROPOSAL.md:11` instead sends unsupported Field/direct domains through an old unobserved write followed by metadata failure. An unconditional provider request would therefore break this existing success control. This is a static contract conflict, not an executed failure or repaired source result.

INT adopts preserving old compatibility while keeping observation coverage truthful. Distinguish prebind unsupported availability from an actual attempted metadata Size, Allocation or Correspondence fault. An unsupported domain may use the existing one old unobserved write and return the old successful Source with no Ruby observation, without claiming a complete-zero batch, genuine provider, Source/Original/input grant or full B3 readiness. Actual new metadata faults retain deferred first-error behavior after every old writer, admission and close Result. Once a genuine Root is bound, do not downgrade or hide its first failure. An optional request may instead be omitted only under an actually proved same-read condition, never an incomplete count or model/name heuristic.

Reconcile this distinction against all actual None/batch consumers, ownership and error channels before implementation. Unsupported promised providers remain explicit feature acceptance blockers even when old success is preserved. Keep every current1208 test body and attribute, including this control, unchanged. End the retained source verification phase with actual Source210 frozen and prepare a fresh normal compatibility revision for different contract assessment. No cap/allowance, fake Root, new completed receipt or silent acceptance waiver is permitted. NextQ680.

## Q-S961-INT-680, checkpoint the stopped retained provider drafts accurately

The Q663 author corrected the stop acknowledgment: before the compatibility source phase ended, it had created incomplete unsealed retained P/D/R draft images while T remained exact Source210. No image was applied to an actual tree, compiled, parsed, formatted, executed or sealed. The earlier no-image wording must not be carried forward as the final stopped state. Root's opaque current-file custody at `.claude/scratch/S96.1-restart-20261116-1/Q663-STOPPED-RETAINED-DRAFTS-ROOT-20261123.json` records the four present files and hashes. It certifies their current retained identities, not historical read/write telemetry.

INT adopts preserving those incomplete drafts unchanged as stopped evidence and correcting the existing progress/run-state account. Keep actual Source210 distinct from unsealed draft source. No draft is approved, applied or treated as a compiler result. The separate Q679 normal compatibility revision must disclose the author timeline and stopped identities without using draft code as accepted contract authority. Retained source writing stays ended until the revised contract receives different assessment and Root reauthorizes that phase. No product rerun or formal status change follows this provenance correction. NextQ681.

## Q-S961-INT-681, keep the new Vec-error assertions strict-Clippy compatible

After the separate F355 sourcepass1 reported0 findings, Root identified three new test-only err().expect spellings whose declared success type is Vec<u8>. They occur at `.claude/scratch/F-X355-remaining-lower-publication-source-20261123/fixed/document.rs:38321`,38347 and38385, on body_item_xml and ParagraphRootPublication::finish. The pinned strict Clippy err_expect rule was already observed in the sprint. These Debug-capable success types permit exact expect_err assertions. This is a static source finding, not an executed F355 compiler failure. No F355 source image has been applied or run.

INT adopts replacing exactly those three new Vec-success spellings with expect_err, preserving messages, actual error predicates and every production/old test byte. Leave the opaque session, ScopedWordSource and target-envelope success cases unchanged where Debug is unavailable. Add no lint suppression or Debug/model implementation. Keep the sealed49 packet and ended sourcepass1 unchanged, prepare a fresh retained correction and obtain a different affected sourcepass2 before actual selection. Broader F355 source/cfg/borrow, compiler/runtime, funding and formal/final gates remain open. NextQ682.

## Q-S961-INT-682, box the new paragraph fixture for the existing body variant

F355 first actual CHECK exits101 with E0308 at retained Q681 document.rs38371. The new ledger/refusal test constructs BodyContent::Paragraph with CT_P, while the existing variant at document.rs11318 requires Box<CT_P>. The actual stream is `.claude/scratch/F-X355-remaining-lower-publication-run1-20261123/FIXED-CHECK.stdout.jsonl`. Two compiler-message events represent this one cause and the compiler summary. This is a build failure, with no LIB, catalogue, body or saved211 result. Fresh stopped5567/220/6 guard remains exact.

INT adopts wrapping that one new fixture operand in Box::new, preserving the actual paragraph, ledger/refusal assertions, production and every old test byte. No API, model or lint allowance changes. Prepare a fresh retained one-edit correction, obtain different affected sourcepass3 and only then apply and rerun affected qualification. Existing source49 and Q681 remain immutable. Root source writer pauses with exact stopped source. Full runtime, funding, exports/HLD, clients and formal/final gates remain open. NextQ683.

## Q-S961-INT-683, discriminate a genuine reached paragraph header refusal

F355 saved211 passes all three actual gates with zero compiler messages and its own1386-name catalogue preserves old1380 plus six new cases. New bodies01to03 pass. Body04 exits101 at corrected document.rs38347, where expect_err receives actual successful paragraph bytes with xmlns:a=urn:changed. The fixture imported xmlns:a=urn:original and assumed changing that unused declaration must conflict. Later scoped-header and missing-target assertions are unvisited, as are bodies05/06 and all40 requested old controls. Exact actual stdout/stderr and fresh stopped5567/220/6 guard remain under `.claude/scratch/F-X355-remaining-lower-publication-run2-20261123`. This failure is not a genuine behavioral RED for the new APIs.

INT adopts a different bounded diagnosis against actual existing declaration/header rules before correction. Determine whether the fixture assumes an unsupported conflict or the selected writer violates the approved own-header contract. Select a genuine existing reached refusal discriminator, preserving supported declarations and every old test, production policy and prior success. Do not weaken refusal assertions or invent a later visited frontier. Preserve source211 unchanged while the normal diagnosis is independently prepared. Any correction needs affected source assessment before application. Full runtime, funding, clients and formal/final gates remain open. NextQ684.

## Q-S961-INT-684, defer newly requested prepared read metadata faults before the read

The fresh Q663/Q679 retained feasibility phase found a concrete error-channel gap before source writing. Source210 text.rs13125/13140 enables event positions when text_facts is requested. Its Ruby branch at13171-13175 then selects ControlSourceCursor::capture_element instead of the old unobserved capture. In `.claude/scratch/F-X358-q664-namespace-closure-source-20261123/fixed/document.rs:4056`, new capture-map extend/slice Results propagate through `?`, then the run/parser and document.rs9093 return that parse Err before old preparation/write/admission/close. Q679 proposal54 requires newly requested metadata failures to remain separate. The current optional retention is constructed after this read. This is a static contract gap, not an observed runtime failure or proof of a reachable particular allocator input. No new source image has been written in this fresh phase.

INT adopts creating the optional first-read metadata handback before the existing read and carrying it through the same actual reader/capture transaction. Preserve old byte capture and semantic parse errors as immediate old Results. Newly requested map/read-fact Size, Allocation or Correspondence must retain earliest cause, disable only optional metadata and continue the already-consumed old reader with its genuine old semantic input. No second reader, retry, undifferentiated caught parse Err, unsupported downgrade, extra input grant or hidden Root is allowed. Preserve the first metadata cause through old commit/write/admit/close error priority. End source preparation and prepare a finite normal read-producer contract, including exact Ruby input-dependent validation, for different assessment before fresh source authorization. Current actual Source210 and stopped old unsealed drafts remain unchanged. NextQ685.

## Q-S961-INT-685, qualify the retained ledger refusal using its actual reservation policy

F355 saved212 passes all3 actual Cargo gates with zero compiler messages and own1386 catalogue byte-exact211. New bodies01to04 each pass. Body05 exits101 at current document.rs38423:42: expect_err nonempty finish must use actual refused ledger receives successful paragraph bytes with xmlns:ledger and fldSimple. Its source-order prerequisites establish the original positive allowance/emission, actual successful one-unit debit on the same work and an actual usizeMAX reservation error with refused=true. They do not by themselves prove that every later smaller reservation is forbidden by the existing work policy. Body06 and all40 requested old controls remain UNRUN. Fresh full own5567/220/6 stopped guard matches. Actual streams remain under `.claude/scratch/F-X355-remaining-lower-publication-run3-20261123`.

INT adopts a different bounded diagnosis of actual ledger identity, reservation/error semantics and the approved no-reset cumulative-work contract before any correction. Determine whether a real work replacement occurs or this injected error leaves valid unused budget under the existing policy. Preserve the same actual work, existing source/credit rules and all old tests. A decisive refusal must arise from an actually reached existing cumulative reservation boundary, with its injection status explicit. Do not redefine a failed reservation as permanent global failure, reset/exhaust private counters, invent producer exhaustion or weaken the retained-work contract. Keep source212 frozen, obtain a concrete reviewed correction and different affected source assessment before application. Escalate this distinct next test frontier rather than patching from expected output. Full funding, later cases, clients and formal/final gates remain open. NextQ686.

## Q-S961-INT-686, count the actual prepared observation map vectors accurately

Different Q684 contractpass1 reports0 defects,0 smells and1 nitpick. Its N1 cites the normal proposal117/119 claiming seven vector fields. Actual WordSourceMap at `.claude/scratch/F-X358-q664-namespace-closure-source-20261123/fixed/document.rs:324` has scalar length and six Vec fields: pieces, word_events, publication, publication_windows, publication_owned and ordinary_owned. This is an exact source-inventory wording error, not a product/runtime failure.

INT adopts correcting both counts to six and naming all six actual vectors, retaining the distinct obligation to enumerate and fund every new nested optional buffer and to check scalar arithmetic. Add no field and waive no allocation/error obligation. Preserve normal49 and ended pass1 unchanged, prepare a fresh exact normal correction and obtain affected pass2 until0 defects,0 smells and0 nitpicks before contract adoption or fresh source authority. Current actual Source210 stays unchanged. NextQ687.

## Q-S961-INT-687, cite the actual Field output-metric assignment

Different Q685 contractpass1 reports0 defects,0 smells and1 nitpick. Its N1 identifies the enabling metric citation in normal PROPOSAL72 and STATIC-PROOF20 as T4029, which is documentation. The actual field_output_metric assignment is `.claude/scratch/F-X355-remaining-lower-publication-source-20261123/fixed/text.rs:4024`. The corresponding CITATION-CHECKS coordinates also need4024. Actual two-scenario policy and source/runtime observations are unchanged.

INT adopts correcting exactly those three ordinary records and the canonical proposal mirrors, preserving normal90 and ended pass1 unchanged. Prepare an exact normal citation correction and obtain affected pass2 until0 defects,0 smells and0 nitpicks. No product, test scenario, allowance, query or source lease change follows. Current actual Source212 stays frozen. NextQ688.

## Q-S961-INT-688, preserve the action-specific Ruby capture input request

Different Q684 caller-closure pass1 reports0 defects,1 smell and0 nitpicks. S1 cites normal proposal69 selecting R615 PlainInput from cursor presence alone. Actual Ruby captures every started child, but requests field_input only for Properties, Text and Base. The retained raw branch requests none. Selecting PlainInput for raw children adds semantic input/map/Arc work, contrary to old None behavior. The actual branch is pinned in `.claude/scratch/F-X358-q684-private-caller-closure-design-20261123/excerpts/R585-719.txt:31`, with the raw action at excerpt77. This is a located contract/resource smell, not an executed failure.

INT adopts an exact action-sensitive selection: Properties/Text/Base use PlainInput only under their original cursor condition, while retained raw stays Plain with its existing separate raw-fact observation. Specify how the existing pure action is available before the one capture without duplicating classification or moving any fallible semantic operation across old byte-capture errors. Preserve genuine old map/input Result priority and all ordinary None allocations, with no discarded new semantic input, new protocol, registry or second capture. Preserve normal44 and ended pass1 unchanged, prepare a bounded normal correction and obtain affected assessment before source authority. Actual Source210 remains unchanged. NextQ689.

## Q-S961-INT-689, prove the foreign current binding before the role discriminator

F355 saved213 passes all3 actual Cargo gates with zero compiler messages and own1386 catalogue byte-exact212. New bodies01to05 each pass, including both corrected ledger scenarios. Body06 exits101 at current document.rs38483:9: the actual parsed-header binding list does not satisfy any w=urn:foreign entry. No actual binding values are printed. Later duplicate-visit assertions and all40 requested old controls remain UNRUN. Fresh full own5567/220/6 stopped guard matches. Actual streams remain under `.claude/scratch/F-X355-remaining-lower-publication-run4-20261123`.

INT adopts a different bounded diagnosis of this sibling namespace premise, linked to Q683's actual current-owned binding invariant. Confirm actual fixture retention and old/new writer roles before changing anything. A genuine foreign-current-binding case needs an actual retained owned use and modeled/header prerequisites, not imported unused declaration text alone. Preserve supported additions, old source policy, exact baseline byte comparison and the independent duplicate-visit discriminator. Reassess every remaining new fixture premise against the actual existing rules instead of another expected-output patch. Keep source213 frozen, obtain a concrete reviewed correction and different affected source assessment before actual selection. Do not infer unprinted binding values or call this prerequisite failure behavioral RED. Full controls, funding and formal/final gates remain open. NextQ690.

## Q-S961-INT-690, extract the actual foreign selector Result in the new premise

Different F355 sourcepass6 reports1 defect,0 smells and0 nitpicks. D1 cites retained Q689 fixed document.rs38484: the new assert receives paragraph_root_has_foreign_word directly, but its unchanged definition at15416 returns Result<bool>. This is a static type defect in Root's new premise, not an executed compiler failure. Actual Source213 remains unchanged.

INT adopts requiring that real selector Result to succeed with expect, then asserting its actual boolean. Preserve the selector call and true predicate, not is_ok or an assigned value. Correct only that expression in a fresh retained packet, preserving all old source, other new cases, header premises and the original1059-byte own-through-EOF suffix. Keep source10 and ended pass6 unchanged and obtain affected sourcepass7 until0 defects,0 smells and0 nitpicks before actual selection. NextQ691.

## Q-S961-INT-691, enter the owned Ruby function before borrowing its captured bytes

The F358 retained source author stopped before Ruby integration at a concrete owned-boundary conflict. Corrected Q684 proposal59 selects from_captured_with_prepared_facts with the old owned raw Vec and a PreparedReadObservation that itself borrows those same child bytes. The actual call corresponds to T13179, while existing authority baseline ruby.rs475-494 takes ownership, borrows raw only inside from_raw_with_facts, then moves it into source_fact after real success. Passing a borrowed raw slice and moving its Vec in the same new call cannot express the required safe ownership contract. This is a source-backed borrow inference, not a compiler execution.

INT adopts changing only the owned boundary's cohesive fifth operand to carry actual captured-map/status/output borrows without a bytes borrow. Construct the four-borrow observer inside that function after actual raw ownership arrives, lend it to the single actual borrowed read, end that borrow, then preserve the old typed/raw source-fact move frontier. Borrowed downstream readers keep their existing observation shape. No parent-buffer substitution, duplicate raw clone, premature source_fact installation, unsafe, new input/Root/grant or extra parse is permitted. Prepare a separate normal exact caller/lifetime revision for different assessment before source writing resumes.

The source phase has ended with preliminary unapproved T/D/core afterimages, unchanged P/revision/Ruby and0 new tests. CHECKPOINT-MANIFEST seals their present identities and13 edit equations, not a reviewed source candidate. Root authenticated that checkpoint and all6 before/current records, then freshly confirmed actual Tree2 siximages still equal Source210 in Q691-ROOT-STOPPED-SOURCE-AUTH. Preserve this new stopped evidence unchanged, separate from the earlier excluded unsealed Q663 drafts. No actual source/compiler/runtime or formal status changed. NextQ692.

## Q-S961-INT-692, keep legacy and prepared fragment maps as separate one-pass outputs

The F358 retained source author stopped before emitter edits at a concrete private result-channel gap. Q691 corrected Q684-PROPOSAL.md64 selects a completion with both legacy facts and separate prepared facts, while row65 supplies the emitter only an optional borrowed PreparedReadObservation and preserves its three-result tuple. Fresh authority baseline text.rs36038-36045 and36183 return only the existing optional map, and ruby.rs845-860 installs that actual map into legacy facts. Q691 explicitly preserves every original old facts/input value, so a genuine mixed Some/Some call cannot replace the old map with the new observation map, disable old facts after a new fault or assume both descriptors share a root. This is a source-backed callable-contract defect, not an executed compiler or runtime failure.

INT adopts a cohesive seventh private operand containing the actual borrowed new observation and a separate mutable optional new-map destination. Keep the existing six operands and three-result tuple/map as the legacy channel. Update both genuinely rooted maps during the same actual piece visitor, with a new metadata fault disabling only the new channel. Preserve old semantic map/facts allocation and Result policy, old errors before deferred new metadata faults, all old arities/None paths and the exact old tuple. No eighth operand, public tuple/carrier/API change, second visit/emission/parse, map substitution, equality-based provenance, new Source/Root/grant or narrowed mixed-request contract is permitted.

End the current retained source phase and preserve its unapproved six-image checkpoint unchanged. Prepare a separate normal exact completion/emitter/caller/lifetime amendment for different assessment before source writing resumes. Actual Tree2 remains Source210, with no actual selection or Rust execution. All1208 old bodies and16 None controls remain protected. NextQ693.

## Q-S961-INT-693, synchronize the checked-slice API inventory with its existing owner

During the Q692 normal amendment, the author identified a stale current private API inventory name. Q691 corrected API-CLOSURE.json175 still selects WordSourceMap::prepared_slice, while the binding INT checked-slice reuse ruling selects direct use of existing WordSourceMap::slice_for_ruby_observation at fresh authority baseline document.rs1346-1513. The existing operation already supplies the checked fallible six-vector slice, and introducing an alias or forwarding wrapper is expressly forbidden. This is a current documentation-name mismatch, not a code or runtime failure.

INT adopts synchronizing that one row to the actual existing owner with its unchanged two-operand self/range signature and typed result policy. Include an explicit separate naming-only edit, inverse and current-owner proof in the Q692 normal packet for affected independent assessment. Preserve unrelated rows and every historical sealed packet. No new helper, public API, caller, allocation/error policy, source change or status is selected. Q692 continues to own only the separate fragment-map output amendment. NextQ694.

## Q-S961-INT-694, compose the shared final core capture channels

Normal cross-story inspection identified a final-union callable gap across F353, F355, F346 and F358. The F358 selected checked capture starts from own210 raw_xml.rs206-210 with a three-input common body and assigns its new fourth operand to typed optional metadata failure. Own214 F355 raw_xml.rs343-348 already assigns operand four to CaptureBirthRanges, while the F346 qualified-producer proposal38-47 adds a fifth budget/physical observation operand to that different body. F353's selected generic Reader<R> additionally requires its genuine remaining-slice projection and one shared event/emission loop. These separate prototype signatures do not yet define one composable final private body. This is a final contract/integration finding, not a failure of either frozen private prototype.

INT adopts designing one cohesive private capture-channel frame, nongeneric in its data, plus the already selected genuine remaining-function-pointer operand in the single generic common capture body. Preserve public widths plain2, mapped4, birth4, checked-source5 and accounted-birth6. Preserve old infallible legacy collection, existing fallible birth and F346 shared first-error/budget/physical ordering, and F358's separate typed Size/Allocation/Correspondence channel. Keep the actual Reader/writer/event order and all old Result/EOF behavior. Do not conflate failure owners, duplicate capture/parser/emission, infer source from equal bytes, add a quota/reset/upward dependency, widen mapped capture to arbitrary inputs or silently change selected public APIs.

Prepare the exact common frame/caller/lifetime/error/loop equations in a normal shared-contract packet for different assessment. No public frame or new grant is selected. Existing private F358 Source210 preparation continues unchanged against its explicit frozen authority, and this finding supplies no code-union permission or new prototype behavior. The final integrated core must consume the eventual reviewed common contract before formal completion or final verification. All affected plans must acknowledge that common contract when adopted. NextQ695.

## Q-S961-INT-695, distinguish client source lines from assertion sites

Independent F-X355 canonical API inventory contract pass1 N1 cites the current normal PROPOSAL.md23 and historical lower-client compilation HND.md7. Both describe154 source lines as154 positive assertions. The actual pinned154-line positive client has20 assertion macro sites, some inside loops. No client assertion has run. This wording is a factual evidence-description nitpick, not a failed metadata compilation or a measured runtime count.

INT adopts a separately retained corrected inventory revision that says all assertions in the154-line positive client remain unrun, with20 static macro sites only as a source count. Preserve both sealed original packets and their failed/limited review history. Record an explicit correction to the historical handoff through the new supplement, without rewriting its manifest or compiler evidence. A different affected pass must reach0 defects,0 smells and0 nitpicks before inventory adoption. No source, compiler/runtime result, API, status or final acceptance changes. NextQ696.

### Q694 bounded contract assessment adopted

Normal32 shared-core contract and different pass1 are fully consumed and postauthenticated, with0 defects,0 smells and0 nitpicks. The four sole F353/F355/F346/F358 plans now select one four-input generic private body, nongeneric channel frame and genuine remaining function pointer, with exact public widths2/4/4/5/6 and independent failure owners. Earlier separate prototype signatures are frozen local descriptions, not final-union call recipes. Current F358210 work continues unchanged. Actual source union, both genuine reader instantiations, protected callers, behavior/funding and every formal/final gate remain pending.

### Q695 correction and finite API inventory adopted

Root fully consumed the corrected14-member revision, complete proposal and historical handoff supplement, independently reproduced the forward/inverse/diff and154-line/20-static-site equations, fully read different affected pass2 and postauthenticated all14 plus original16. Pass2 reports0 defects,0 smells and0 nitpicks, SHA256efc84b58411dcc68d761f3d62e1bd7560b51efb390d62a171240ece8ce9c2fe2. The initial Root direct-pin key assumption failed read-only and was corrected before all20 identities were verified. Original sealed evidence stays unchanged. All assertions in the154-line positive client remain unrun.20 is a static macro-site count, not a dynamic result. Q695's wording correction is complete within this bounded evidence description.

Adopt the owner-qualified declaration inventory for subsequent F355 client work: canonical45 operation methods plus separate Source::as_bytes form bridge46, disjoint from7 retained model borrowed accessors. Prototype214 has48 operation methods plus the same accessor, with45 unchanged shared signatures and3 additions. The selected8 additions comprise those3 and5 methods on their other actual owners, with3 named lower public types. Core capture is separate. Neither count arithmetic nor selected-client compilation qualifies all53 governing declarations. Complete actual final-source inventory/client compilation, canonical integration/HLD10, runtime assertions, provider/funding/B1/B2, Native/upper/package, SemVer/F321 and formal/final gates remain open. The next normal full-client design has no compiler or source authorization by implication.

## Q-S961-INT-696, preserve inherited validator errors beside typed optional faults

The retained F358 author identified an exact preseal error-channel ambiguity. Q673's shared validator preserves its existing actual OxmlError Result, and Q679 PROPOSAL step5 returns actual collection/validation Err through the four-input Result<Option<tuple>> helper. Current sole F358 plan6691 instead says all terminal-helper faults use one Cell<Option<DirectRubyMetadataFailure>>, whose selected values are only Size/Allocation/Correspondence. That blanket wording does not define preservation of an arbitrary inherited validator OxmlError without silently classifying or replacing it. The concrete affected calls are the newly conditional existing returned_block_inputs and shared returned-Ruby validator inside the substantive terminal helper. This is a contract gap, not an executed Rust failure.

INT adopts retaining one sticky typed cell for newly generated read/mutation/terminal Size/Allocation/Correspondence causes, while preserving actual inherited collection/validator OxmlError unchanged through the helper Result and coordinator's owned deferred error. Define chronological exclusivity explicitly: typed cause is checked before those calls, any intervening typed failure returns immediately, an inherited Err ends that optional helper work, and fallback performs the one old unobserved write with no bound Root or later optional producer. Never infer an error category from a string or wildcard-map inherited Err to Correspondence. Never copy read faults into another independently ordered owner. Actual old read/edit/validation/registration/write/admission/close errors retain their real priority. Bound provider completion and first-error policy remain exact.

End the current retained source phase at this boundary with all six images, ten prospective tests, full literal equations and current protection status preserved in a STOP checkpoint. Actual Source210 and all Rust/runtime/formal states remain unchanged. Prepare the exact current contract/error-owner/caller/coordinator revision for different assessment before a new source grant. No arbitrary new fault enum, public carrier, API, cap, allocation grant, Root or behavior waiver is selected. NextQ697.

### Q696 bounded error-channel contract adopted

Normal23 and different pass1 fully consumed and postauthenticated,0 defects,0 smells and0 nitpicks. The sole F358 plan/progress now explicitly keep typed causes in the sticky cell with typed-stop Ok(None), cell-first coordinator interpretation and unchanged inherited OxmlError Result. Actual helper-local registration failure moves through its existing field before later work, while delivered/bound completion and chronological first failure remain exact. All16 current mirror edits/inverses and4 full diffs reproduce. No actual source/Rust/status change follows. STOP41 stays immutable and unapproved. Fresh source authority and different source assessment precede selection.

## Q-S961-INT-697, correct prose punctuation in the adopted error contract

The actual post-adoption prose gate reports two violations in the sole F358 plan, at6692 and7440. One is the Q696 amended Q684 paragraph and one is the Root adoption paragraph. The same two clauses appear in local progress. These are prose semicolons prohibited by the standing voice rule. The failed gate is retained as a real failure, not a passed verification.

INT adopts replacing only those two separators with full stops and capitalizing the following sentence in each current mirror. Preserve every API, error-owner, typed-stop, chronology, source/Root and acceptance statement. Keep sealed historical normal/review/source packets unchanged. Run the prose and diff gates and obtain a different bounded punctuation assessment. No product, test, source authority, status or runtime change is selected. NextQ698.

### Q697 punctuation correction adopted

Root fully read different punctuation pass1,0 defects,0 smells and0 nitpicks, SHA25650652a739d3aa5e7a9cd9b6ffbfd2849a83e7681d8cca38f75b285bfb081975a, and postauthenticated all7 members. Four punctuation/capitalization edits across the current plan/progress preserve every other byte and the Q696 error/chronology contract. The actual failed prose gate remains failed evidence. Subsequent separate prose and diff gates both exit0, with0 prose violations. No sealed historical record, product, test, API, status or runtime changes.

## Q-S961-INT-698, define bounded encoded physical marker classification

The actual Source189 metadata reader stops at selected Begin XML close, T13128-13134. Its same-read accepted Begin receipt cannot classify later encoded Separate/End. The existing qualified physical profile rejects ampersand-containing type values, and the newly adopted public API feasibility10/different pass1 proves only that inspected whole-value convenience APIs do not supply the selected Q669 allocation/refusal interface. Borrowing a canonical event producer that never ran, invoking a second XML read or treating Cow as no allocation cannot close this remaining accepted-domain gate. This is a concrete producer/decoding contract gap.

INT adopts designing a narrowly scoped no-heap complete-value marker classifier inside the existing physical observer, using only its one already selected attribute iterator and actual borrowed first-qualified value. This is an explicit new physical decoding design direction, not a claim that old semantic code classified later events. Prefer fixed scalar/stack comparison state, no decoded String, no extra XML read, no extra attribute iterator or marker replay. Keep actual inherited scope/duplicate policy and exact complete begin/separate/end matching. Reference grammar, arbitrarily long legal leading zeros, malformed/unknown/resolver/feature behavior and lexical-unavailable versus real Size/Allocation must be explicit. Every additional byte visit is prepaid with a checked bound under the one original Q669 ledger. No fixed digit quota, copied allowance, unchecked library-allocation assumption or free metadata is permitted.

Prepare a concrete normal contract with exact private caller/result shape, grammar/feature/parity proof, cost/error/None/ownership/source/survivor obligations and discriminating cases. No helper implementation, source/API/trait/module/feature is selected before different assessment. The existing conditional Begin-only profile remains current until that full amended contract is actually adopted. Semantic Begin/ffData/name acceptance, actual physical End, strict birth/source/copy/constructor/register/push/survivor, parent/query/named-intrinsic and all unresolved domains remain mandatory. Source189 is unchanged, no F346 source lease or fullB2/funding/formal claim follows. NextQ699.

## Q-S961-INT-699, make the checked growth owner visible to its actual caller

Source pass1 D1 cites candidate document.rs4070/4086 calling text.rs3588 private DirectRubyMetadataFailure::next_length. The sibling call is not callable with its current privacy.

INT adopts widening only that existing substantive checked helper to pub(crate), which its actual text and document callers require. Preserve checked arithmetic, error category, method body and all public APIs. No new wrapper, helper duplication or exported public API is selected.

Register this as an S96.1 F358 remediation. Preserve sealed candidate44 and the ended nonzero source pass1. A new retained sibling must carry exact source/full inverses/protection and all affected new tests, then receive another different source assessment. Actual Source210, saved214, all old1208/995/16 controls and formal states remain unchanged. No actual selection or Rust is permitted before the source pass reaches0 defects,0 smells and0 nitpicks.

## Q-S961-INT-700, validate backing before classifying displacement

Source pass1 D2 cites candidate raw_xml.rs140/143 and current Q684 producer policy. A distinct longer copied input can reach unsupported displacement before its live suffix pointer is checked, hiding a required Correspondence cause.

INT adopts validating the actual claimed backing/suffix pointer relation before classifying nonzero/non-BOM displacement as genuinely unsupported. Preserve genuine expanded-mode behavior, actual old byte capture/Result and every ordinary None/map path. Add a real-reader discriminator for distinct longer copied backing and a genuine same-allocation unsupported displacement control, with no equality-derived origin or fake producer.

Register this as an S96.1 F358 remediation. Preserve sealed candidate44 and the ended nonzero source pass1. A new retained sibling must carry exact source/full inverses/protection and all affected new tests, then receive another different source assessment. Actual Source210, saved214, all old1208/995/16 controls and formal states remain unchanged. No actual selection or Rust is permitted before the source pass reaches0 defects,0 smells and0 nitpicks.

## Q-S961-INT-701, connect private Ruby compatibility facades to ordinary callers

Source pass1 D3 cites candidate ruby.rs961/1072. Private complete_fragments and parse_ruby_content facades have no remaining real caller and introduce dead_code under the strict gate, while the selected ordinary None-facade equation is disconnected.

INT adopts routing actual ordinary None callers through those existing compatibility functions, with the prepared Some callers using the prepared-capable body. Keep one substantive algorithm, avoid recursive facade dispatch, preserve old inputs/flags/error/drop behavior and protected tests. Do not suppress dead_code, remove the contracted compatibility seam or invent a consumer.

Register this as an S96.1 F358 remediation. Preserve sealed candidate44 and the ended nonzero source pass1. A new retained sibling must carry exact source/full inverses/protection and all affected new tests, then receive another different source assessment. Actual Source210, saved214, all old1208/995/16 controls and formal states remain unchanged. No actual selection or Rust is permitted before the source pass reaches0 defects,0 smells and0 nitpicks.

## Q-S961-INT-702, cite the actual prepared formatter completion

Source pass1 N1 cites SOURCE-PROOF.md51 pointing at older-provider document.rs8344, while actual new format_paragraph completion is9832 in that candidate. The real completion is present but the supporting citation identifies the wrong provider.

INT adopts recomputing the final prepared-format completion citation from the corrected source and keeping older provider references separate. Preserve actual completion/lifetime/error behavior. Repair only the evidence citation and any directly repeated current proof location. No runtime/completion credit follows.

Register this as an S96.1 F358 remediation. Preserve sealed candidate44 and the ended nonzero source pass1. A new retained sibling must carry exact source/full inverses/protection and all affected new tests, then receive another different source assessment. Actual Source210, saved214, all old1208/995/16 controls and formal states remain unchanged. No actual selection or Rust is permitted before the source pass reaches0 defects,0 smells and0 nitpicks.

NextQ703. These four findings are separate from Q698 F346 design work.

## Q-S961-INT-703, keep the property None facade live in non-test code

The remediation caller sweep found the direct analogue of Q701 in sealed candidate44: private CT_RubyPr::from_raw at ruby.rs154 is referenced only by unchanged cfg(test) bodies at1563/1582/1597/1622. The actual Properties caller at733 always selects from_raw_with_prepared_facts. Root independently checked those exact declarations/calls in the immutable candidate. Test-only references do not keep this private facade live in the non-test library or satisfy the real ordinary None caller equation. This is an additional concrete caller/lint finding discovered during Q701 remediation.

INT adopts routing the actual Properties child_output=None caller through the existing four-input from_raw facade and using its prepared counterpart for a real Some request. Preserve the single substantive body, all old flags/input/maps/error/None behavior and all protected test bodies. Do not suppress dead_code, remove the contracted seam, add fake callers or introduce recursive facade dispatch. Include this third private seam in the affected caller/non-test sweep and independent source pass2. Current retained source owner must acknowledge this narrow added recommendation before that edit. Actual Source210/Rust/status are unchanged. NextQ704.

## Q-S961-INT-704, route the owned Ruby None caller through its compatibility entry

Sealed candidate44 ruby.rs513 preserves from_captured_with_facts, but its only old-reference call is cfg(test) at1365. The actual run parser selects the prepared owned entry even on a None request.

Root performed a finite literal-name census across all27 recorded rdocx-oxml src Rust files, merging immutable candidate44 selected files with freshly authenticated own210 remaining source. There are no name-string hits outside the selected six. This is a token/caller locator, not a parser/cfg or imported-body proof. Module-local ordinary versus cfg(test) classification remains explicit. The exact current production None caller is genuine, not an invented consumer.

INT adopts actual run-parser None dispatch through the existing owned4 facade, with real Some dispatch to prepared5. Preserve exact raw ownership, Q691 bytes-free fifth operand, one body, old flags/input/drop/result and protected tests. No facade removal, duplicate algorithm, fake consumer, new public API/width or old-body exception is selected. The current source owner must record a pre-edit delta acknowledgment, then include this seam in the full non-test/ordinary None caller proof and different source pass2. Current authority210 stays exact and no actual source/Rust/formal status changes.

## Q-S961-INT-705, route the ordinary Ruby projector through its six-input entry

Sealed candidate44 text.rs18443 preserves the old six-input projector, while the actual Ruby caller at1231 always selects the prepared entry. The source author identified no ordinary old-projector call in the authorized six.

Root performed a finite literal-name census across all27 recorded rdocx-oxml src Rust files, merging immutable candidate44 selected files with freshly authenticated own210 remaining source. There are no name-string hits outside the selected six. This is a token/caller locator, not a parser/cfg or imported-body proof. Module-local ordinary versus cfg(test) classification remains explicit. The exact current production None caller is genuine, not an invented consumer.

INT adopts dispatching the real Ruby caller to the existing projector6 on None and prepared7 on a real Some request. Preserve the single substantive body, actual current/frozen selection, old tuple/maps/flags/error and no recursion or warning suppression. No facade removal, duplicate algorithm, fake consumer, new public API/width or old-body exception is selected. The current source owner must record a pre-edit delta acknowledgment, then include this seam in the full non-test/ordinary None caller proof and different source pass2. Current authority210 stays exact and no actual source/Rust/formal status changes.

## Q-S961-INT-706, route the borrowed Ruby None caller through its private entry

Sealed candidate44 ruby.rs653 preserves private from_raw_with_facts, but the preceding Self call at646 belongs to the cfg(test) from_raw_with_texts wrapper. The real owned-entry caller always selects the prepared borrowed entry. The source author corrected its earlier production-call classification.

Root performed a finite literal-name census across all27 recorded rdocx-oxml src Rust files, merging immutable candidate44 selected files with freshly authenticated own210 remaining source. There are no name-string hits outside the selected six. This is a token/caller locator, not a parser/cfg or imported-body proof. Module-local ordinary versus cfg(test) classification remains explicit. The exact current production None caller is genuine, not an invented consumer.

INT adopts real owned-entry None dispatch through existing borrowed4 and Some dispatch through prepared5. Preserve owned-then-borrowed Q691 lifetime, no clone/reparse/source-fact duplication, one body and all old tests. No facade removal, duplicate algorithm, fake consumer, new public API/width or old-body exception is selected. The current source owner must record a pre-edit delta acknowledgment, then include this seam in the full non-test/ordinary None caller proof and different source pass2. Current authority210 stays exact and no actual source/Rust/formal status changes.

NextQ707. Root token evidence is .claude/scratch/F-X358-q704-q706-facade-token-inputs-20261123, manifesta3ba885cd25dbfcf1b95ff71c04e59fc0bcd06b8f1d4d668a69a03daa3aa40c6. Prepared-name prefix hits inside selected files require exact-name classification and are not treated as old facade calls.

## Q-S961-INT-707, mark the private paragraph test adapter at its actual boundary

The corrected retained F358 candidate document.rs9845 private parse_source_paragraph wrapper has no production caller in the authorized six. Its exact-name references begin at17643 inside the cfg(test) module introduced at16574. The original formatter now needs the prepared read-output entry. Real production with_properties callers require ordinary/nested outputs absent from this narrower wrapper. Root independently read the wrapper and exact-name/cfg locators. The earlier statement that paragraph adapters retained production callers overstated this particular seam.

INT adopts adding #[cfg(test)] only to this private compatibility wrapper, preserving its existing signature/body and every old test caller. Keep with_properties and with_read_output at their genuine production boundaries with one substantive algorithm. Do not invent a consumer, suppress a warning, discard outputs or introduce recursive dispatch. This is an explicit narrow amendment to earlier broad signature-preservation wording, not a public API change. The source owner must record a pre-edit delta acknowledgment and include the exact cfg/non-test census and protection in different source pass2. Actual Source210/Rust/formal states remain unchanged. NextQ708.

## Q-S961-INT-708, preserve the core pending-birth test across its private observer operand

Fresh ownTree1 Source189 core raw_xml.rs343 defines the four-input private capture_element_in. The pre-edit caller census found two additional existing calls at744 and763 inside pending_birth_failure_preserves_legacy_and_later_geometry_cannot_erase_it, defined at731. The current conditional slice recipe selects its fifth observation operand, but the source authority's old-body exception lists only the two document run-reader test calls. Root independently read both exact core calls and their surrounding assertions. Leaving these adapters undeclared would either break compilation or violate the protected-test boundary.

INT adopts only mechanical final None on these two core calls when the selected private observation operand is added. Recover the entire original test body and assertions exactly by inversing those two literal operand edits. No forwarding wrapper, duplicate algorithm, changed expected value, error-policy rewrite, new public width or Q694 final-union selection is authorized. All seven original core controls remain protected apart from these exact call operands. The immutable authority18 remains unchanged, with this explicit narrow delta governing the new source ACK/protection and different source assessment. No actual source application, Rust or formal state change follows. NextQ709.

## Q-S961-INT-709, rebind the corrected candidate proof authority and repair scope

Independent source pass2 ended with0 defects,0 smells and1 nitpick. Its N2 cites corrected candidate SOURCE-PROOF.md17 identifying fresh authority11 as the previous f73b1ba hash, while actual HND/ACK/PINS select current authority67ee94e0bc69d9c97d203ab2192575cd007f8926d06d70dae0535c4468b914e8. Root also directly found REUSE.json46 still describing the new phase as only Q699 to Q702 despite its acknowledged Q703 to Q707 repairs. That second stale sentence arrived after the ended report and was not assessed there. Both are retained-template rebinding omissions, with no source mismatch or product defect established.

INT adopts a separate immutable proof correction selecting the actual67ee authority and full Q699 to Q707 repair scope. Preserve candidate51 and ended pass2, SHA2569d61dcf25e47f2bd91518b52b7e616238a1274a648357887d47e578d8cbaf243. All six corrected source images,131 equations,12 full diffs and17 UNRUN bodies must remain byte exact. Show both literal documentary edits, inverses and full differences in the new supplement, bind it explicitly to candidate51 and obtain different affected evidence assessment to0 defects,0 smells and0 nitpicks before actual application or Rust. No source or old-test edit, new body/width, runtime credit or formal transition follows. NextQ710.

## Q-S961-INT-710, keep terminal vectors typed as genuine borrowed references

Actual run28 CHECK exited101. Its E0308 diagnostics cite document.rs6763/6771 and6799/6807, with returned tuple mismatches at6815. The first pointer-equality closure makes unconstrained Vec inference select raw pointers, but the actual pushed and returned tuples contain borrowed CT_Text and byte slices. Duplicate library/test diagnostics are the same two type-inference sites.

INT adopts explicit existing borrowed tuple vector types at the two declarations, preserving actual model lifetimes, pointer-equality guards, source facts, capacity/error policy and return contract. Do not cast stored references into raw pointers, copy model data, alter protected tests or widen the helper API.

Preserve ended source/evidence reviews and sealed candidate51/supplement18. New retained remediation must show exact source delta/inverses/full differences, all old1208/995/16 and17 new bodies unchanged, actual same-tree source identity, and different affected source assessment before Root application and another actual compile. CHECK101 is retained failed compilation, not semantic RED. Clippy, library linking and all17 new bodies remain UNRUN. Saved214 remains exact,215 unassigned, no formal state changes.

## Q-S961-INT-711, end the failed factory holder borrow before the ordinary write

Actual run28 CHECK E0502/E0499 cites document.rs9774 holding the mutable field_work lease in Option<Result<...>>, with forbidden fallback borrows at9796 and9801. The generic unavailable match binding retains the holder destructor until after fallback, despite the intended prebind-only error branch. Library/test copies are the same actual borrow conflict.

INT adopts consuming all factory outcomes explicitly before selecting the ordinary fallback, so every possible holder/lease borrow is ended before model_source_output and the single old final write. Retain one actual factory attempt, explicit lease drop on success, saved actual inherited Err, one selected write, real capture/admission/close/completion and old Result priority. Do not clone a lease/work object, add another factory attempt, retry after success, fabricate capture or add a forwarding helper.

Preserve ended source/evidence reviews and sealed candidate51/supplement18. New retained remediation must show exact source delta/inverses/full differences, all old1208/995/16 and17 new bodies unchanged, actual same-tree source identity, and different affected source assessment before Root application and another actual compile. CHECK101 is retained failed compilation, not semantic RED. Clippy, library linking and all17 new bodies remain UNRUN. Saved214 remains exact,215 unassigned, no formal state changes.

## Q-S961-INT-712, use the direct optional capture relation in the checked event path

Actual run29 two-crate CHECK passed0 with no diagnostics. Strict two-crate CLIPPY exited101 on unnecessary_lazy_evaluations at core raw_xml.rs409, duplicated for library/test. The separately requested remaining rdocx lint also stops at that same core prerequisite and establishes no rdocx lint result. The expression metadata.as_ref().and_then with a closure returning ranges.as_ref performs no lazy work and is rejected under the required warnings policy.

INT adopts the direct Option::and of those existing borrowed Options. Preserve exactly the same optional checked relation, subsequent position/error/old byte behavior and all14 core old-plus-new test bodies. Borrowing ranges.as_ref is a fixed pure Option borrow, with no observer, payload scan, allocation, request or new variable None-path work. Do not add a lint allowance, wrapper or API. Root may prepare this one literal retained core edit with exact inverse/differences, fresh own-tree identity/protection and different affected source assessment before application. All source history and failed lint observations remain immutable. LIB linking and all17 new bodies remain UNRUN, no semantic RED or formal transition follows. NextQ713.

## Q-S961-INT-713, combine the ordered conditional at document.rs3958

Actual run30 two-crate CHECK passed0 with no diagnostics. Strict CLIPPY101 reports clippy::collapsible_if at crates/rdocx-oxml/src/document.rs:3958. This is one of15 distinct source sites, with library/test duplicate diagnostics retained. LIB and all17 new bodies remain UNRUN.

INT adopts the exact short-circuit condition or let-chain combination at this site. Preserve left-to-right predicate evaluation, checked arithmetic and reservation frontiers, early typed stops, actual old Result and every statement in the guarded body. Do not evaluate a fallible inner action when its outer condition is false or suppress the lint.

Register this separate S96.1 F358 remediation. Root may batch the15 exact production-source lint edits with unchanged old1208/995/16 and17 prospective bodies, complete inverses/differences/source protection and different affected source assessment before application. Preserve actual failed gate records and all sealed predecessors, with no semantic RED or formal transition inferred.

## Q-S961-INT-714, combine the ordered conditional at document.rs6599

Actual run30 two-crate CHECK passed0 with no diagnostics. Strict CLIPPY101 reports clippy::collapsible_if at crates/rdocx-oxml/src/document.rs:6599. This is one of15 distinct source sites, with library/test duplicate diagnostics retained. LIB and all17 new bodies remain UNRUN.

INT adopts the exact short-circuit condition or let-chain combination at this site. Preserve left-to-right predicate evaluation, checked arithmetic and reservation frontiers, early typed stops, actual old Result and every statement in the guarded body. Do not evaluate a fallible inner action when its outer condition is false or suppress the lint.

Register this separate S96.1 F358 remediation. Root may batch the15 exact production-source lint edits with unchanged old1208/995/16 and17 prospective bodies, complete inverses/differences/source protection and different affected source assessment before application. Preserve actual failed gate records and all sealed predecessors, with no semantic RED or formal transition inferred.

## Q-S961-INT-715, combine the ordered conditional at document.rs6624

Actual run30 two-crate CHECK passed0 with no diagnostics. Strict CLIPPY101 reports clippy::collapsible_if at crates/rdocx-oxml/src/document.rs:6624. This is one of15 distinct source sites, with library/test duplicate diagnostics retained. LIB and all17 new bodies remain UNRUN.

INT adopts the exact short-circuit condition or let-chain combination at this site. Preserve left-to-right predicate evaluation, checked arithmetic and reservation frontiers, early typed stops, actual old Result and every statement in the guarded body. Do not evaluate a fallible inner action when its outer condition is false or suppress the lint.

Register this separate S96.1 F358 remediation. Root may batch the15 exact production-source lint edits with unchanged old1208/995/16 and17 prospective bodies, complete inverses/differences/source protection and different affected source assessment before application. Preserve actual failed gate records and all sealed predecessors, with no semantic RED or formal transition inferred.

## Q-S961-INT-716, combine the ordered conditional at document.rs6642

Actual run30 two-crate CHECK passed0 with no diagnostics. Strict CLIPPY101 reports clippy::collapsible_if at crates/rdocx-oxml/src/document.rs:6642. This is one of15 distinct source sites, with library/test duplicate diagnostics retained. LIB and all17 new bodies remain UNRUN.

INT adopts the exact short-circuit condition or let-chain combination at this site. Preserve left-to-right predicate evaluation, checked arithmetic and reservation frontiers, early typed stops, actual old Result and every statement in the guarded body. Do not evaluate a fallible inner action when its outer condition is false or suppress the lint.

Register this separate S96.1 F358 remediation. Root may batch the15 exact production-source lint edits with unchanged old1208/995/16 and17 prospective bodies, complete inverses/differences/source protection and different affected source assessment before application. Preserve actual failed gate records and all sealed predecessors, with no semantic RED or formal transition inferred.

## Q-S961-INT-717, combine the ordered conditional at document.rs6653

Actual run30 two-crate CHECK passed0 with no diagnostics. Strict CLIPPY101 reports clippy::collapsible_if at crates/rdocx-oxml/src/document.rs:6653. This is one of15 distinct source sites, with library/test duplicate diagnostics retained. LIB and all17 new bodies remain UNRUN.

INT adopts the exact short-circuit condition or let-chain combination at this site. Preserve left-to-right predicate evaluation, checked arithmetic and reservation frontiers, early typed stops, actual old Result and every statement in the guarded body. Do not evaluate a fallible inner action when its outer condition is false or suppress the lint.

Register this separate S96.1 F358 remediation. Root may batch the15 exact production-source lint edits with unchanged old1208/995/16 and17 prospective bodies, complete inverses/differences/source protection and different affected source assessment before application. Preserve actual failed gate records and all sealed predecessors, with no semantic RED or formal transition inferred.

## Q-S961-INT-718, combine the ordered conditional at document.rs6666

Actual run30 two-crate CHECK passed0 with no diagnostics. Strict CLIPPY101 reports clippy::collapsible_if at crates/rdocx-oxml/src/document.rs:6666. This is one of15 distinct source sites, with library/test duplicate diagnostics retained. LIB and all17 new bodies remain UNRUN.

INT adopts the exact short-circuit condition or let-chain combination at this site. Preserve left-to-right predicate evaluation, checked arithmetic and reservation frontiers, early typed stops, actual old Result and every statement in the guarded body. Do not evaluate a fallible inner action when its outer condition is false or suppress the lint.

Register this separate S96.1 F358 remediation. Root may batch the15 exact production-source lint edits with unchanged old1208/995/16 and17 prospective bodies, complete inverses/differences/source protection and different affected source assessment before application. Preserve actual failed gate records and all sealed predecessors, with no semantic RED or formal transition inferred.

## Q-S961-INT-719, combine the ordered conditional at document.rs6679

Actual run30 two-crate CHECK passed0 with no diagnostics. Strict CLIPPY101 reports clippy::collapsible_if at crates/rdocx-oxml/src/document.rs:6679. This is one of15 distinct source sites, with library/test duplicate diagnostics retained. LIB and all17 new bodies remain UNRUN.

INT adopts the exact short-circuit condition or let-chain combination at this site. Preserve left-to-right predicate evaluation, checked arithmetic and reservation frontiers, early typed stops, actual old Result and every statement in the guarded body. Do not evaluate a fallible inner action when its outer condition is false or suppress the lint.

Register this separate S96.1 F358 remediation. Root may batch the15 exact production-source lint edits with unchanged old1208/995/16 and17 prospective bodies, complete inverses/differences/source protection and different affected source assessment before application. Preserve actual failed gate records and all sealed predecessors, with no semantic RED or formal transition inferred.

## Q-S961-INT-720, combine the ordered conditional at document.rs6700

Actual run30 two-crate CHECK passed0 with no diagnostics. Strict CLIPPY101 reports clippy::collapsible_if at crates/rdocx-oxml/src/document.rs:6700. This is one of15 distinct source sites, with library/test duplicate diagnostics retained. LIB and all17 new bodies remain UNRUN.

INT adopts the exact short-circuit condition or let-chain combination at this site. Preserve left-to-right predicate evaluation, checked arithmetic and reservation frontiers, early typed stops, actual old Result and every statement in the guarded body. Do not evaluate a fallible inner action when its outer condition is false or suppress the lint.

Register this separate S96.1 F358 remediation. Root may batch the15 exact production-source lint edits with unchanged old1208/995/16 and17 prospective bodies, complete inverses/differences/source protection and different affected source assessment before application. Preserve actual failed gate records and all sealed predecessors, with no semantic RED or formal transition inferred.

## Q-S961-INT-721, combine the ordered conditional at document.rs6713

Actual run30 two-crate CHECK passed0 with no diagnostics. Strict CLIPPY101 reports clippy::collapsible_if at crates/rdocx-oxml/src/document.rs:6713. This is one of15 distinct source sites, with library/test duplicate diagnostics retained. LIB and all17 new bodies remain UNRUN.

INT adopts the exact short-circuit condition or let-chain combination at this site. Preserve left-to-right predicate evaluation, checked arithmetic and reservation frontiers, early typed stops, actual old Result and every statement in the guarded body. Do not evaluate a fallible inner action when its outer condition is false or suppress the lint.

Register this separate S96.1 F358 remediation. Root may batch the15 exact production-source lint edits with unchanged old1208/995/16 and17 prospective bodies, complete inverses/differences/source protection and different affected source assessment before application. Preserve actual failed gate records and all sealed predecessors, with no semantic RED or formal transition inferred.

## Q-S961-INT-722, combine the ordered conditional at document.rs6765

Actual run30 two-crate CHECK passed0 with no diagnostics. Strict CLIPPY101 reports clippy::collapsible_if at crates/rdocx-oxml/src/document.rs:6765. This is one of15 distinct source sites, with library/test duplicate diagnostics retained. LIB and all17 new bodies remain UNRUN.

INT adopts the exact short-circuit condition or let-chain combination at this site. Preserve left-to-right predicate evaluation, checked arithmetic and reservation frontiers, early typed stops, actual old Result and every statement in the guarded body. Do not evaluate a fallible inner action when its outer condition is false or suppress the lint.

Register this separate S96.1 F358 remediation. Root may batch the15 exact production-source lint edits with unchanged old1208/995/16 and17 prospective bodies, complete inverses/differences/source protection and different affected source assessment before application. Preserve actual failed gate records and all sealed predecessors, with no semantic RED or formal transition inferred.

## Q-S961-INT-723, combine the ordered conditional at document.rs6801

Actual run30 two-crate CHECK passed0 with no diagnostics. Strict CLIPPY101 reports clippy::collapsible_if at crates/rdocx-oxml/src/document.rs:6801. This is one of15 distinct source sites, with library/test duplicate diagnostics retained. LIB and all17 new bodies remain UNRUN.

INT adopts the exact short-circuit condition or let-chain combination at this site. Preserve left-to-right predicate evaluation, checked arithmetic and reservation frontiers, early typed stops, actual old Result and every statement in the guarded body. Do not evaluate a fallible inner action when its outer condition is false or suppress the lint.

Register this separate S96.1 F358 remediation. Root may batch the15 exact production-source lint edits with unchanged old1208/995/16 and17 prospective bodies, complete inverses/differences/source protection and different affected source assessment before application. Preserve actual failed gate records and all sealed predecessors, with no semantic RED or formal transition inferred.

## Q-S961-INT-724, consume the final retained-output option directly

Actual run30 two-crate CHECK passed0 with no diagnostics. Strict CLIPPY101 reports clippy::needless_option_as_deref at crates/rdocx-oxml/src/placeholder.rs:1817. This is one of15 distinct source sites, with library/test duplicate diagnostics retained. LIB and all17 new bodies remain UNRUN.

INT adopts using the existing final retention Option directly at this last-use site. Preserve its actual mutable referent, installed commit/address and drop frontier, with no new borrow/clone/helper or warning allowance. Confirm that no later use requires retaining the Option.

Register this separate S96.1 F358 remediation. Root may batch the15 exact production-source lint edits with unchanged old1208/995/16 and17 prospective bodies, complete inverses/differences/source protection and different affected source assessment before application. Preserve actual failed gate records and all sealed predecessors, with no semantic RED or formal transition inferred.

## Q-S961-INT-725, combine the ordered conditional at ruby.rs1062

Actual run30 two-crate CHECK passed0 with no diagnostics. Strict CLIPPY101 reports clippy::collapsible_if at crates/rdocx-oxml/src/ruby.rs:1062. This is one of15 distinct source sites, with library/test duplicate diagnostics retained. LIB and all17 new bodies remain UNRUN.

INT adopts the exact short-circuit condition or let-chain combination at this site. Preserve left-to-right predicate evaluation, checked arithmetic and reservation frontiers, early typed stops, actual old Result and every statement in the guarded body. Do not evaluate a fallible inner action when its outer condition is false or suppress the lint.

Register this separate S96.1 F358 remediation. Root may batch the15 exact production-source lint edits with unchanged old1208/995/16 and17 prospective bodies, complete inverses/differences/source protection and different affected source assessment before application. Preserve actual failed gate records and all sealed predecessors, with no semantic RED or formal transition inferred.

## Q-S961-INT-726, combine the ordered conditional at ruby.rs1207

Actual run30 two-crate CHECK passed0 with no diagnostics. Strict CLIPPY101 reports clippy::collapsible_if at crates/rdocx-oxml/src/ruby.rs:1207. This is one of15 distinct source sites, with library/test duplicate diagnostics retained. LIB and all17 new bodies remain UNRUN.

INT adopts the exact short-circuit condition or let-chain combination at this site. Preserve left-to-right predicate evaluation, checked arithmetic and reservation frontiers, early typed stops, actual old Result and every statement in the guarded body. Do not evaluate a fallible inner action when its outer condition is false or suppress the lint.

Register this separate S96.1 F358 remediation. Root may batch the15 exact production-source lint edits with unchanged old1208/995/16 and17 prospective bodies, complete inverses/differences/source protection and different affected source assessment before application. Preserve actual failed gate records and all sealed predecessors, with no semantic RED or formal transition inferred.

## Q-S961-INT-727, use the direct optional transported-piece length

Actual run30 two-crate CHECK passed0 with no diagnostics. Strict CLIPPY101 reports clippy::unnecessary_lazy_evaluations at crates/rdocx-oxml/src/text.rs:36607. This is one of15 distinct source sites, with library/test duplicate diagnostics retained. LIB and all17 new bodies remain UNRUN.

INT adopts an explicit prepared-map presence guard around the same borrowed piece-kind match, preserving lazy selection when observation is None. Transport length is fixed scalar work and Generated/Escaped remain None. Preserve old/new independent map cursors, piece order, actual old write/error and no new payload work under an absent observer. This removes the redundant closure without evaluating the piece-kind match on None. Do not add a lint allowance or callback.

Register this separate S96.1 F358 remediation. Root may batch the15 exact production-source lint edits with unchanged old1208/995/16 and17 prospective bodies, complete inverses/differences/source protection and different affected source assessment before application. Preserve actual failed gate records and all sealed predecessors, with no semantic RED or formal transition inferred.

NextQ728.

## Q-S961-INT-728, close the canonical observing-row handback without production layout promotion

Pre-edit Source189 inspection found CompletedComplexField.observation and ComplexFieldGroup.observation at T15144-15160, ComplexFieldBuilder.result_observations at15163-15178 and InstructionPart::NestedObserved at33165-33169 are cfg(test)-only. Promoting them would widen ordinary production storage. Source-contract-closure PROPOSAL27 already says new canonical rows stay outside the arena and preserves these layouts. Its52 refers to the ORIGINAL row moving into original geometry, not a license for new metadata there. The remaining concrete gap is the exact production sidecar completion/group/cache/instruction handback composition. Root independently read these definitions and clauses.

INT adopts dedicated flat observing sidecars moved through actual completion, grouping, cache, consumed-instruction and survivor events. Keep every historical model-adjacent field/variant and cfg guard exact, no cloned geometry handles or new ordinary element width. Prepare a minimal normal contract for exact producer/consumer/callable/move/None/storage/payment/error equations under existing source-closure, instruction, survivor and caller-union clauses. Dependent coordinator source edits wait different contract assessment and Root adoption. Independent already-selected source work may continue.

Register this S96.1 F346 remediation. Actual Source189 and current conditional candidate scope remain unchanged. General named matching-start, parent union transport/fixture admission, full B2/funding/provider and formal/final gates remain open.

## Q-S961-INT-729, state eager cached-child helper evaluation precisely

Different captured-event domain contract pass1 ended0 defects,0 smells and1 nitpick, report SHA256ef1e8b0786a334ea7f43df84fe9a96257f0399fdd11357f190d1695945086255. Its N1 cites proposal19 saying the hypothetical getter avoids consulting parsed_cached_child_runs. Actual T7731 eagerly evaluates that Option::or argument. Actual constructor parsed_cached_runs=None makes the helper filter traversal unvisited, while earlier Some(empty) wins. The child-free conclusion remains conditional and valid. Root fully read the report and the supplied defining getter/helper.

INT adopts a separate immutable wording correction that distinguishes eager helper evaluation, its actual None input with no traversal and the selected preceding Some(empty). Preserve all actual constructor conditions and the proposed observer never calling those getters. Preserve normal10 and ended report, show exact documentary replacements/inverses/differences and obtain different affected assessment. No source/body/API/domain acceptance, added payment, runtime or full-story approval follows the correction.

Register this S96.1 F346 remediation. Actual Source189 and current conditional candidate scope remain unchanged. General named matching-start, parent union transport/fixture admission, full B2/funding/provider and formal/final gates remain open.

## Q-S961-INT-730, describe preserved file modes precisely in the lint handoff

Root found wording in sealed lint candidate HND.md7 saying the virtual recipe changes four source sizes/hashes/modes. Actual source equations change only sizes/hashes and preserve every mode. The source/virtual records are correct, but listing modes as changed is imprecise evidence wording.

INT adopts a separate bound handoff correction to state that the four source sizes/hashes change while modes remain preserved. Keep all31 candidate members, all41 source equations, eight differences,15 lint sites and protected old/new tests exact. Submit the handoff supplement together with the candidate for different affected source/evidence assessment before actual application. No code, API, runtime, semantic RED or formal transition follows this wording fix. NextQ731.

## Q-S961-INT-731, qualify the genuine late old-error fixture through the actual formatter

Actual run31 passed both-crate CHECK, strict CLIPPY and LIB preparation with zero diagnostics. Saved215 rdocx and216 core expose1455 and50 actual tests, with all17 new source labels admitted once. Exact executions passed16 and failed1. The failed new body fx358_q696_late_namespace_error_precedes_typed_and_inherited_causes panics at current document.rs16729 because actual helper/final-write/admission/close/old-Err counters are all0, not all1. Mode0 therefore never qualifies the claimed late-error frontier and modes1/2 are not reached. No old-error-precedence result follows, and the actual returned error text was not printed by this assertion.

INT adopts retaining the failed qualification and first exposing the actual error/mode/counters in this NEW test's diagnostic output, without changing any expected frontier or error comparison. Then select a genuine public-format fixture that actually reaches helper, selected final write, admission, namespace close and actual old Err. Healthy mode must have a real delivered aggregate and completion, while typed and inherited fallback modes preserve their distinct real causes. No fabricated Root/capture/work/model state, old semantic error hook, branch substitution, bypassed precondition, zero frontier expectation or lowered assertion is permitted. A diagnostic rerun is failed qualification until a real fixture passes all prerequisites. Any necessary helper extent must be requested precisely before inspection.

Only this prospective new test body may change under the fixture remediation. Protect old1208/995/16 and all16 other new bodies, preserve saved215/216 and failed run31. New source/test differences and actual outcomes require different assessment before renewed claims. General RED/GREEN/mutants/funding/provider/B3/formal/final gates remain open. NextQ732.


Q-S961-INT-728 bounded contract adoption: normal26 and23 pins authenticated,812 original excerpt lines exact. Different contract pass1 is0 defects,0 smells,0 nitpicks. The sole F346 plan now selects all new coverage rows/queries outside historical arena storage and concrete private handback recipes. Retained implementation remains incomplete and unrun, dependent edits require owner acknowledgment. Full B2, funding/provider, formal and final gates remain open.


Q-S961-INT-729 bounded correction adopted after different0 defects,0 smells,0 nitpicks. Original10/supplement10/51 pins and literal forward/inverse/full diffs authenticate. Eager cached-child helper wording is corrected in the sole F346 contract. Strict constructor/paired-Start facts remain conditional. New event-domain semantics, actual parent union and genuine fixture admission remain unselected/open. No implementation or acceptance credit.


## Q-S961-INT-732, bind new coverage to the actual current reader input

The F346 source owner found that Source189 paragraph core T23007-23024 receives a Reader, root, optional ControlSourceCursor and output, while the old whole-input borrow is supplied only by cfg(test) legacy_forms. New production coverage remains a nongeneric state/budget output and cannot borrow that historical tuple or retain a copied/reconstructed input. Root inspected the actual core and D3412-3425 existing cursor input plus D3469-3487 same-reader fact guard.

INT adopts the recommendation to specify one private current-slice cursor borrow operation for the actual existing input. Its exact callable/lifetime, remaining-pointer/length and BOM displacement proof, work charge and None path require a bounded normal contract and different assessment before dependent edits. Preserve every existing operand/public facade/model width, the one Q669 ledger, old semantic priority and protected controls. Missing actual input makes new coverage unavailable. Never recover bytes through backward pointer reconstruction, model scans, copied source, fake input or a lifetime-generic output carrier. This is current Source189 conditional scope, not Q694 final generic capture union.

Register this S96.1 F346 remediation. Source/cfg/borrow/compiler/runtime, actual parent union and genuine fixture admission, general named matching-start, full B2/funding/provider and formal/final gates remain open. NextQ733.


Q-S961-INT-731 reviewed diagnosis adopted after normal6/41 direct pins authenticate and different0 defects,0 smells,0 nitpicks. Known namespace fixture becomes explicitly early-refusal coverage in a separately reviewed source phase. Actual optional-refusal consumption remains qualification, and terminal unconsumed control is not inherited precedence. Original all-frontier late-old-error obligation remains required OPEN. No provider/error-coverage/final completion credit.


Q-S961-INT-732 exact current-reader contract adopted after normal15/13 pins/103 original lines authenticate and different0 defects,0 smells,0 nitpicks. Private stored-input borrow, measured0/3 displacement, same-ledger32/3 precharges, old coordinate/None/Result protection are governing in the sole F346 plan. Retained source requires owner ACK and later independent/source/runtime gates. No formal status or full acceptance change.


## Q-S961-INT-733, qualify the admitted canonical encoded namespace scope

Actual pristine Source189 fixture admission now passes both new D and T bodies after CHECK0, strict Clippy0 and library preparation0 with zero diagnostics. Own catalogue1403 admits both tests. Each exact body passes1 test with0 ignored and1402 filtered. The T stored Parsed scope prints the encoded canonical-w binding followed by w, rather than the proposed literal single-entry [w] profile. Actual stderr is .claude/scratch/F-X346-q675-actual-baseline-admission-run1-20261123/T-FLAT-SCOPE.stderr. The old parser and scope vector were never coerced.

This exposes a concrete qualification gap in the proposed captured-event profile. INT adopts a bounded normal proof for this exact genuine canonical encoded binding plus actual Word prefix, including its actual namespace/event producer and fixed-scope conflict rules. Preserve the already reduced flat constructor/name/register facts and canonical Q675. Do not force [w], erase carried bindings, claim an implicit binding or generalize to arbitrary/rebound scopes. Complete same-source parent membership, actual capture/birth/survivor and every remaining intrinsic stay mandatory.

Register this S96.1 F346 remediation. Different contract assessment and Root adoption precede any event-domain scope implementation or positive relation selection. Actual two-case admission does not prove named rows, Word behavior, source-survivor, funding/provider/full B2 or formal/final acceptance. NextQ734.


Q-S961-INT-733 exact encoded-scope contract adopted after normal8/15 pins and different0 defects,0 smells,0 nitpicks. Root explicitly selects the reviewed strict NEW external captured-event/captured-only union design for the retained F346 prototype, after actual pristine fixture admission/flat-state qualification. Canonical Q675 and all same-instance producer/member/parent/survivor/Pending/payment gates remain intact. Whole-plan approval, general remaining domains, implementation/runtime/funding/provider/full B2/formal/final acceptance remain open. NextQ734.


## Q-S961-INT-734, close standalone coverage read-origin ingress

The source owner found the standalone coverage2 admission template uses admitted.controls_for(xml), whose cursor has no operation field registry. Actual Source189 ControlSourceCursor::capture_element_in at D3509-3511 falls back without a Field map when field_origins is absent. ScopedWordOperation supplies its real registry at D8276-8279, but that operation is not an operand of the selected public coverage2 API. Root inspected the actual guard. The selected universal mapped.register requirement therefore does not yet describe the standalone public ingress.

INT adopts a distinct genuine standalone read-origin handback for coverage, preserving public2 and actual old mapped-None semantics. Use the actual Q669 admission, current input, capture/birth and real accepted factory/source-push events. Preserve the operation-backed path and its actual mapped.register requirement separately. Do not fabricate a registry event, Source/Original credit, operation, map, scope or healthy zero, and do not add an API operand. A bounded normal contract must give the exact producer/consumer/caller/error/payment/custody equations before standalone dependent source edits. Any disposable registry alternative must first prove genuine provenance, allocation/error handling and absence of new source or Field-work grants, never assume them.

Register this S96.1 F346 remediation. Different contract assessment and Root adoption precede the ingress change. Independent selected source work may continue. Actual same-instance source/member/parent/survivor, full B2/funding/provider and formal/final gates remain open. NextQ735.


## Q-S961-INT-735, define one joint captured-stage finisher

Independent selected-profile composition pass1 found1 defect,0 smells,0 nitpicks, report SHA25640b5a00f34c6ae8125eadaf8bff7a2b42fbe2d033d65e06e6365f0d15bb500bf. D1 cites corrected event proposal35 and member PRODUCER-CONSUMER4: separate query and by-value member finishers lack one composed ownership handback for the same stage. The current selection states the one-stage invariant but lacks the exact replacement callable. Root fully read the report.

INT adopts one substantive three-input accepted-source finisher consuming the real captured stage once and returning one LegacyRetainedBatch containing both the actually issued captured query and independently classified members. Replace the two standalone prospective recipes, do not add a forwarding wrapper or second stage. Declare the existing owner-disposition handback explicitly in the cohesive output if needed, without deriving classification from counts. Specify NoOwnForm, unavailable own query, member-only accepted source, Deferred and metadata failure, preserving older Pending/member completeness and whole-batch moves. No clone, repeat capture, equality lookup, fake Root or complete-empty substitute is allowed.

Register this S96.1 F346 remediation. A normal exact joint contract, different composition assessment and Root adoption precede dependent finisher edits. All old source/factory/registry Results and the standalone ingress distinction stay mandatory. Source/runtime/funding/provider/full B2 and formal/final gates remain open. NextQ736.


Q-S961-INT-735 joint-finisher contract adopted after normal10/9 documentary pins and different composition pass2 at0 defects,0 smells,0 nitpicks. One substantive finish_captured_simple consumes the same stage once, classifies members independently and returns members plus the actual compact own query in one batch. Explicit split budget/Pending/owner output replaces all three prospective competing finishers. Root receipt .claude/scratch/S96.1-restart-20261116-1/F346-Q735-ROOT-ADOPTION-20261123.json records authentication and limits. Q734 independent adoption is still required before dependent source edits. Actual source/type/borrow/runtime, complete same-instance producers/member/parent/survivor, funding/provider/full B2/formal/final remain open. No formal status change. NextQ736.


## Q-S961-INT-736, correct the Complex projector Reader inventory

The F353 normal author found the Root continuation-input HND overstates that project_complex_fields does not construct a Reader. Frozen Source141 text.fixed.rs15359 creates a real slice Reader for hyperlink scope, inside15348-15377. Root inspected this exact branch. The main paragraph grammar Reader and capture remain in the supplied parent entry, while this separate scope Reader remains part of the actual projector.

INT adopts the factual correction. Preserve the sealed earlier input as history and use the explicit supplemental correction. The proposed isolated no-hyperlink profile does not visit this branch, which must be stated as an input-profile restriction rather than absence of a Reader. No source change, general hyperlink support, parser execution or G3/G4 credit follows. The real run-source retention continuation is supplied separately. Register this F353 documentary remediation in S96.1. Different assessment of the resulting normal contract remains required. NextQ737.


## Q-S961-INT-737, reconcile exact ingress acceptance payload spelling

Independent affected composition pass2 found0 defects,0 smells,1 nitpick, report .claude/reviews/F-X346-q734-q735-acceptance-payload-composition-pass-2.md SHA2565a7438368fcbfeee48a1df4266ab4dd9a38ea28a153da4073e52e2262b31c0fd. N1 cites Q735 PROPOSAL25 tuple-wrapper names versus Q734 PROPOSAL98 struct variants. Q734 owns this payload, and its intended provenance is coherent, but repeated Rust-shaped declarations differ. Root fully read the report.

INT adopts the recommendation for a narrow bound documentary correction: preserve both sealed packets and replace the adopted Q735 tuple-wrapper spelling with the exact Q734 struct-variant enum. No new wrapper types, semantics, arity, stage, source change or operation. Independently assess the affected correction before dependent source authorization. Q734 adoption is pending this closure. Source/runtime/funding/provider/full B2/formal/final remain open. Register this F346 remediation in S96.1. NextQ738.


Q-S961-INT-734 and Q-S961-INT-737 contracts adopted after normal13/24 direct pins and correction11/6 pins, exact forward/inverse/full diffs, and different clean ingress pass1 plus affected pass3 at0 defects,0 smells,0 nitpicks. Receipt .claude/scratch/S96.1-restart-20261116-1/F346-Q734-Q737-ROOT-ADOPTION-20261123.json records Root consumption and exact bounds. Q734 owns exact struct variants, superseding Q735 stale tuple-wrapper wording without new types. Genuine one-token ingress preserves standalone mappedNone, one ledger, paid complete child linkage and cleanup, actual old error priority and all-push acceptance. Retained owner ACK may resume selected conditional source, not actual application or runtime before source seal/review. Actual child/member/parent/survivor, funding/provider/full B2/formal/final remain open. No formal status change. NextQ738.


F353 Q694 bounded real prepared-reader reduction adopted after normal10/33 pins/16 reproduced Source141 excerpts and different0 defects,0 smells,0 nitpicks. Receipt .claude/scratch/S96.1-restart-20261116-1/F353-Q694-READER-REDUCTION-ROOT-ADOPTION-20261123.json records exact limits. Existing WordXmlInput gets checked descriptor-only bounded windows with fill_buf/consume/len/chunks agreement. Actual Simple capture and paragraph run/raw retention through Complex projection are located. Q736 corrects the hyperlink-scope Reader inventory. The real prepared producer, complete parser/cursor bridge and full metric-current completion remain pre-source gates. Second production capture instantiation is still unimplemented. No F353 plan approval, claim, source lease, provider/funding or formal/final credit. NextQ738.


## Q-S961-INT-738, carry the pre-factory physical packet through Simple output

Retained source owner found the adopted Simple output at Q728 PROPOSAL21 has an optional birth and a post-factory captured stage output, but no owned input for the complete pre-factory physical packet. Survivor38 PROPOSAL18-44 requires that packet at the source-retention helper, while its stage at74-80 already requires the actual constructor-issued source receipt. Root inspected both declarations. Inventing a receipt before the constructor or carrying only birth loses the genuine capture/domain chain.

INT adopts the minimal cohesive private output amendment, physical: Option<LegacyCapturedPhysical>, as an owned pre-factory input consumed once by actual source retention. The separate captured stage slot remains only the actual successful factory output. Preserve helper/public arities, one stage/birth/domain, existing model/cfg/old None schedule, original Pending and semantic Result priority. A bounded exact caller/move amendment and different assessment precede dependent source edits. No second capture, receipt, wrapper, clone or source grant. Register this F346 remediation in S96.1. Actual source/type/borrow/runtime/parent/survivor/funding/provider/full B2/formal/final remain open. NextQ739.


Q-S961-INT-738 exact physical-input contract adopted after normal6/5 direct pins authenticate and different independent0 defects,0 smells,0 nitpicks, report SHA256cad61fb312a144d476aaa55469b4ac7dcaa4ae43f653909a12b081f58b31df3e. One owned physical input supplies the completed packet to existing Simple output before actual source construction, separate from post-factory captured stage. One packet/birth moves summary to body to existing six-input helper, then genuine constructor receipt and all-push stage acceptance. Source owner ACK precedes dependent retained edits. Receipt .claude/scratch/S96.1-restart-20261116-1/F346-Q738-ROOT-ADOPTION-20261123.json. Actual source/borrow/runtime/parent/member/survivor/funding/provider/full B2/formal/final remain open. No formal status change. NextQ739.


## Q-S961-INT-739, hand completed derived measurement to copy preparation

The bounded prepared-producer author found a missing private handback in adopted contracts. G4 CONTRACT35 obtains prepare eligibility through map/facts, with its unchanged four operands, while complete at37 first receives chunks. Complete-image CONTRACT55-61 defines DerivedFieldImage with facts, raw_len, atoms and producer but no completed derived measure, and75 requires an actual derived parse. Semantic closure CLOSURE-MATRIX109-150 returns Measured and keeps prepare/complete without specifying how that actual completed current/summary reaches the row. Original facts.current cannot stand in for changed derived current. Root inspected those exact declarations.

INT adopts a bounded private record amendment: stage the actual same-window completed DerivedFieldMeasure in that same genuine derived image/map row after measure succeeds, bound to its actual operation, collector, current owner, frame and complete image. Existing prepare consumes its eligibility through that row, without new parameters, public certificates, ambient queues or renewed grants. Exact clipping, clone/move, error, live revalidation, no-copy/replay and once-per-actual-buffer rules must be specified in the normal producer contract and independently assessed before dependent source. Actual materialization remains the sole earning event. Register this F353 remediation in S96.1. Source/type/borrow/fullmetric/runtime/G3/G4/funding/provider/formal/final remain open. NextQ740.


F353 Q694 bounded parser/cursor bridge adopted after normal10/24 direct pins and reproduced18-site equation, different independent0 defects,0 smells,0 nitpicks, report SHA2563f44b5694dd41b57240f6c7cd885687d6200d8bc149c3c03661dd788de3cc6a4. Existing five-input paragraph takes one optional concrete frame instead of the cursor operand, using its same cursor, genuine remaining projection and substantive existing mapped capture method item. Noncapture proofs take actual nongeneric remaining/logical observations with old checks and arities, decoder confirmation stays slice-only. Receipt .claude/scratch/S96.1-restart-20261116-1/F353-Q694-CURSOR-BRIDGE-ROOT-ADOPTION-20261123.json. Full private/protected caller census, HRTB/borrow compilation, complete Simple adaptation, actual prepared producer/full metric and genuine two production Reader instantiations remain required before source acceptance. No F353 approval, source lease or formal status change. NextQ740.


## Q-S961-INT-740, correct tracked F353 contract prose at line1331

Actual prose_check flags the newly mirrored sole-plan line1331 for a prose semicolon. INT adopts a sentence separator correction in that tracked copy only. The exact before/after is recorded in .claude/scratch/S96.1-restart-20261116-1/F353-Q740-Q743-PROSE-CORRECTION-20261123.json. Preserve original sealed normal/review operands. No product or substantive contract change, source execution or acceptance follows. Register this F353 remediation in S96.1 and rerun the prose gate. NextQ741.


## Q-S961-INT-741, correct tracked F353 contract prose at line1357

Actual prose_check flags the newly mirrored sole-plan line1357 for a prose semicolon. INT adopts a sentence separator correction in that tracked copy only. The exact before/after is recorded in .claude/scratch/S96.1-restart-20261116-1/F353-Q740-Q743-PROSE-CORRECTION-20261123.json. Preserve original sealed normal/review operands. No product or substantive contract change, source execution or acceptance follows. Register this F353 remediation in S96.1 and rerun the prose gate. NextQ742.


## Q-S961-INT-742, correct tracked F353 contract prose at line1359

Actual prose_check flags the newly mirrored sole-plan line1359 for a prose semicolon. INT adopts a sentence separator correction in that tracked copy only. The exact before/after is recorded in .claude/scratch/S96.1-restart-20261116-1/F353-Q740-Q743-PROSE-CORRECTION-20261123.json. Preserve original sealed normal/review operands. No product or substantive contract change, source execution or acceptance follows. Register this F353 remediation in S96.1 and rerun the prose gate. NextQ743.


## Q-S961-INT-743, correct tracked F353 contract prose at line1371

Actual prose_check flags the newly mirrored sole-plan line1371 for a prose semicolon. INT adopts a sentence separator correction in that tracked copy only. The exact before/after is recorded in .claude/scratch/S96.1-restart-20261116-1/F353-Q740-Q743-PROSE-CORRECTION-20261123.json. Preserve original sealed normal/review operands. No product or substantive contract change, source execution or acceptance follows. Register this F353 remediation in S96.1 and rerun the prose gate. NextQ744.


## Q-S961-INT-744, bind the real copy core to the explicit joined frame

The prepared-producer author found a second missing exact private callable. Frame-routing CONTRACT113 requires a substantive private joined composition body with the same frame, but supplies no exact declaration. Actual Source141 document.fixed.rs7356-7379 compose_sources_classified accepts only pieces and builds assembly internally. Scalar-lock CONTRACT15-40 and semantic closure CLOSURE-MATRIX168 require explicit stack ownership, so public calls or ambient frame presence cannot supply that missing argument. Root inspected the exact actual core and adopted routing row.

INT adopts the minimal private reconciliation: refactor that existing substantive classified copy core to accept the genuine already-built SourceAssembly and actual borrowed ProducerCallFrame. Existing public ordinary and additive entries own their real root frames, while actual private joined callers pass their existing frame. Preserve source_assembly once in original order before sticky/admission, actual typed errors, all old guards and one prepare/complete/materialization algorithm. Producer facts and completed measurement stay in that private assembly/map channel. No public argument, new forwarding-only facade, ambient frame or second copy. The exact return/signature/caller and both-outcome Pending equations require the normal producer contract and different assessment before source. Register this F353 remediation in S96.1. Source/type/borrow/caller/fullmetric/runtime/funding/provider/G3/G4/formal/final remain open. NextQ745.


## Q-S961-INT-745, preserve standalone and joined pending copy frontiers

Prepared-producer both-outcome analysis found a missing return boundary after Q744. G4 CONTRACT47 and sole-plan820 require standalone metadata Pending to finish old checks/reservation then return Err before materialization. A joined Pending instead needs the real unqualified temporary copy for later old errors. Routing CONTRACT113 preserves that distinction, while scalar-lock CONTRACT18-25 supplies frame identity and Pending only. The proposed shared Source-returning classified core cannot choose those distinct copy outcomes from frame presence or serial without an undeclared mode. Root adopts this cited gap without inventing such a flag.

INT selects the minimal substantive preparation and owned pre-copy handback. The common preparation performs old checks/reservation once and returns before copy. Actual standalone and joined callers make their existing G3 continuation choice at that genuine boundary, followed by one shared substantive actual copy completion where required. No check replay, purpose flag, callback, ambient owner, second buffer or public argument. Explicitly amend Q744 prospective private return/callable in the normal contract, with exact old-only versus qualifying G4 transaction, error/partial-effect and allocation ordering. Different assessment and Root adoption precede source. Register this F353 remediation in S96.1. Full producer/borrow/caller/metric/runtime/G3/G4/funding/provider/formal/final gates remain open. NextQ746.


## Q-S961-INT-746, pass the real local input into Complex coverage completion

Source owner found the selected shared LegacyCoverageReadOutput has only state/budget at source-closure PROPOSAL67-70 and ComplexFieldProjection uses that same channel at93. Q728 PROPOSAL25 requires actual input in LegacyCoverageFieldCompletion. Q732 PROPOSAL11 prohibits putting the local input borrow into owned state/query/scope. Root inspected these exact declarations. Run sources or numeric IDs cannot reconstruct the actual Root input at projection.

INT adopts the minimal separate coverage_input: Option<&[u8]> field on existing lifetime-bearing ComplexFieldProjection, borrowing only for that synchronous projection. Keep the existing state/budget pair, all function/public widths and owned layouts unchanged. The real root local getter supplies Some only with proved same input, and ordinary or unproved inner contexts supply None with coverage debt unavailable. Every actual projection literal/destructure must be enumerated and its existing input owner/lifetime proved. No source copy, backwards reconstruction, borrowed owned state or new carrier. A bounded exact input/caller/lifetime/payment contract and independent assessment precede dependent projection edits. Register this F346 remediation in S96.1. Actual source/type/borrow/runtime/parent/member/funding/provider/full B2/formal/final remain open. NextQ747.


Q-S961-INT-746 exact synchronous projection-input contract adopted after normal8/4 direct pins/6 reproduced frozen ranges and different independent0 defects,0 smells,0 nitpicks, report SHA25615ce1eaf948ab474117162d94832d9520d38baf992f2e7e150d1c7fcd951da22. Existing transient ComplexFieldProjection gets optional actual local input borrow, genuine Root Q732 Some only, ordinary or unproved inner None and unavailable debt. State/budget pair and all owned layouts/function widths remain unchanged. Five explicit occurrences and two unchanged .. destructures are classified. Receipt .claude/scratch/S96.1-restart-20261116-1/F346-Q746-ROOT-ADOPTION-20261123.json. Owner ACK precedes dependent retained projection edits. Source/borrow/runtime/parent/member/survivor/funding/provider/full B2/formal/final remain open. No formal status change. NextQ747.


## Q-S961-INT-747, name the shared Simple selector and byte append APIs

Independent Simple contract pass1 found1 defect,0 smells,0 nitpicks, report .claude/reviews/F-X353-q694-simple-input-adaptation-contract-pass-1.md SHA256d79844b72ecd49f48169f158fdd928bf432b905f140802a95c290c33118217c0. D1 cites PROPOSAL19/39/91: new byte append and shared selector have duties/operands but no exact names, receivers, output or return/error handoffs. Root fully read the report.

INT adopts the recommendation to select exact substantive method/function signatures and ordinary/prepared equations. Keep the ordinary selector signature/coercion, same Reader/config/count/error projection and one shared loop. Preserve old source-copy allocation placement and no new recoverable ordinary append failure. An exact bounded normal correction, independent affected assessment and Root adoption precede source. No new source or protected body change. Register this F353 remediation in S96.1. Full Complex/producer/source/runtime/funding/provider/formal/final remain open. NextQ748.


F353 complete Simple input adaptation and Q-S961-INT-747 callable correction adopted after normal10/29 direct pins and correction5/5 pins authenticate, full19-call equation reproduced, and different affected pass2 at0 defects,0 smells,0 nitpicks. The original pass1 D1 remains historical. Receipt .claude/scratch/S96.1-restart-20261116-1/F353-Q747-SIMPLE-ROOT-ADOPTION-20261123.json. One concrete input grammar, protected ordinary selector/coercion/EOF/error and late source-copy order, exact append_to and shared selector signatures govern. Current stays provisional until full factory/whole-window completion. Full Complex/producer/source/caller/type/borrow/runtime/funding/provider/G3/G4/formal/final remain open. No F353 whole-plan approval, source lease or formal status change. NextQ748.


## Q-S961-INT-748, provide the real Source-operation owner at copy completion

Independent prepared-producer pass1 found1 defect,0 smells,0 nitpicks, report .claude/reviews/F-X353-q694-prepared-producer-contract-pass-1.md SHA2569ecdda60e07c948e037c4a75d7e9243f6113886572219fe356c832c767583e0c. D1 cites CALLABLES15/19: completion takes only WordOperationWork but constructs ScopedWordSource, whose actual Source141 materializer clones ScopedWordOperation.identity. Assembly and frame registry/serial do not supply that actual identity. Root fully read the report.

INT adopts the minimal actual-owner channel: consuming PreparedComposedSource completion receives the actual same ScopedWordOperation instead of only its work field, at the same private operand count. Use that owner for its real work transaction and existing Source identity at the actual original construction frontier. No new identity/token/ambient lookup, public argument or second copy. Specify exact owner/caller/lifetime and clone/drop timing for qualifying preparation and OldAlreadyReserved, preserving standalone Pending before materialization and old-only Source-field order. Keep the explicit G4 capacity/generation proof gates. A bounded normal amendment and independent affected assessment precede adoption or source. Register this F353 remediation in S96.1. Source/type/borrow/caller/metric/runtime/funding/provider/G3/G4/formal/final remain open. NextQ749.


F353 producer Q-S961-INT-739, Q-S961-INT-744, Q-S961-INT-745 and Q-S961-INT-748 bounded contracts adopted after normal11/13 direct pins plus correction9/5 pins, governing section snapshots and full edit/inverse/diffs authenticate, different affected pass2 at0 defects,0 smells,0 nitpicks. Receipt .claude/scratch/S96.1-restart-20261116-1/F353-Q739-Q744-Q745-Q748-PRODUCER-ROOT-ADOPTION-20261123.json. Same-row final measured handback, explicit assembly/frame, real reservation-state pre-copy handback and actual Source-operation completion owner govern. Arc-backed capacity/generation/locking stability, same-owner pairing and complete caller/source feasibility remain REQUIRED UNPROVED stop gates. No post-choice new metadata or dropped mandatory positives. Full Complex/source/runtime/funding/provider/G3/G4/formal/final remain open. No F353 plan approval, source lease or formal status change. NextQ749.


## Q-S961-INT-749, bind captured bookmark members to actual neighbouring runs

Retained source owner found a resolver composition gap. Corrected event-domain PROPOSAL9/31 declares real BeforeRun/AfterRun targets, while member-route PROPOSAL23 and PRODUCER-CONSUMER11 require component/event boundary identity without the exact binding from each Empty bookmark to real direct runs. Root inspected those declarations. A range, name or CT_R/projected index cannot create that identity.

INT adopts producer-issued nearest direct-run neighbours in the SAME actually completed fldData component. Each actual supported Empty member retains one physical occurrence with BeforeRun(next real direct r) and AfterRun(previous real direct r) anchors, using the actual ordered capture tape and checked prepaid member-by-run work. Missing neighbours are genuine only after complete producer proof. Include actual paired and Empty direct r occurrences as neighbours, without inventing a supported component from an unsupported run. Eligible named starts match BeforeRun(Begin) or AfterRun(Begin), counted once per actual member. Full ID multiplicity and eligible-start ambiguity are evaluated on the complete census before later external whitespace/source predicates. Two eligible starts remain Ambiguous even if one later gap fails. Initial AfterRun/internal query profiles remain unavailable.

A bounded exact producer/consumer/birth/custody/payment and semantic-stage amendment plus independent assessment precede dependent boundary/resolver edits. Canonical Q675 stays unchanged, no name/ID decoding, second capture/iterator, fresh authority or duplicate membership. Register this F346 remediation in S96.1. Actual source/borrow/runtime/member/parent/survivor/funding/provider/full B2/formal/final remain open. NextQ750.


Q-S961-INT-749 exact captured-neighbour contract adopted after normal6/5 direct pins and different independent0 defects,0 smells,0 nitpicks, report SHA256f420e91806edfa049a520060d1f6bdb6d52d7c6f499f8dc8f881261e4d08f24b. Receipt .claude/scratch/S96.1-restart-20261116-1/F346-Q749-ROOT-ADOPTION-20261123.json. One physical member retains nearest real direct-run neighbours in its same genuine complete source/component domain. Existing paid linear memberpass covers zero-run visits, additional checked product covers nested comparisons. Complete candidate/fullID ambiguity precedes later whitespace/source predicates. Canonical Q675 and unsupported initial AfterRun/internal profiles remain unchanged. Owner ACK precedes retained dependent resolver edits. Actual source/type/borrow/runtime/member/parent/survivor/funding/provider/full B2/formal/final remain open. No formal status change. NextQ750.


## Q-S961-INT-750, preserve later same-key scalar spending outside preparation

Independent Q745 stability pass1 found1 defect,0 smells,0 nitpicks, report .claude/reviews/F-X353-q745-owner-stability-contract-pass-1.md SHA25694749388a35bd5010724cd49e9aaf265f23d829c013108184c7875df392c0b96. D1 cites MUTATION-MATRIX5/14 and PROPOSAL29: the blanket no-balance-access and no-additional-debit language also excludes required later authenticated G=0 spending of genuine prior B outside a live prepared handback. Root fully read the report.

INT adopts the correction. Limit the strict structural/capacity and fixed-balance embargo to the live preparation-to-completion seam. Preserve the adopted actual later scalar route with genuine current Field/key authentication, same normalized mutex, old base first, only that key B for the remainder, simultaneous C consumption and allowance/emitted update, G zero and no global free credit or replay. Name exact owner/callable/demand gates still unclosed rather than prohibiting that required route. Add meaningful residual-B later-spend and wrong-key/replay/live-seam controls. Bounded normal correction and independent affected review precede adoption or source. Register this F353 remediation in S96.1. Actual source/borrow/caller/funding/provider/G3/G4/runtime/formal/final remain open. NextQ751.


F353 bounded Complex final metric contract adopted after normal10/26 direct pins, actual protected numbered body and two-helper-call equation authenticate, different independent0 defects,0 smells,0 nitpicks, report SHA256d61f19d2a4e1f1e65cf184d2dcb5b259c383495e1218f0b2ce27eb3b467902d2. Receipt .claude/scratch/S96.1-restart-20261116-1/F353-Q694-COMPLEX-ROOT-ADOPTION-20261123.json. Same actual Field carries provisional current and real final shape-sensitive Summary through splitter/source/COW/forwarded work and whole paragraph Result. Existing projection width1/Q746 fields and helper width7/protected None remain. Mandatory isolated positives, actual current/window/source/caller/cfg/type/borrow/runtime/funding/provider/G3/G4/formal/final gates remain open. No F353 whole-plan approval, source lease or formal status change. NextQ751.


## Q-S961-INT-751, keep each captured query with its own member domain

Source owner found an exact partition handback gap before merged-batch resolution. Survivor38 PROPOSAL117 retires source_id/owner_id at the finisher, Q735 puts compact queries and members in separate batch fields, and Q749 requires genuine source/component partition before comparing local run keys. Root must not restore retired IDs or discover ownership from equal ranges.

INT adopts one existing pending-origin record per actual captured contribution: LegacyPendingBookmark::Captured owns optional compact query and actual member domain as siblings. Member-only NoOwnForm remains a record with queryNone, and whole-batch append moves records intact. This explicitly replaces the separate captured_members batch field and captured-query-only payload interpretation. Query never owns or clones the domain, no new identity/index/arena/carrier is introduced, and full ID census includes every record before query resolution or consumption. Exact shared-variant/producer/append/census/resolver/error/payment closure needs a bounded normal amendment and different assessment before source. Register this F346 remediation in S96.1. Actual source/borrow/runtime/parent/survivor/funding/provider/full B2/formal/final remain open. NextQ752.


Q-S961-INT-751 exact captured contribution partition adopted after normal6/5 direct pins and different independent0 defects,0 smells,0 nitpicks, report SHA2564d347484a8a5aadaa482381846f0925fd0dab7f1931f915e7091b9e34cf65c55. Receipt .claude/scratch/S96.1-restart-20261116-1/F346-Q751-ROOT-ADOPTION-20261123.json. One existing Captured variant owns optional compact query and actual member domain as siblings. Separate batch captured_members storage is superseded, whole records move through one pending origin channel, including queryNone members in the full census before own-sibling resolution. No retired-ID/range lookup or new identity. Actual new enum size and growth fees remain required. Owner ACK precedes dependent retained edits. Actual source/type/borrow/runtime/parent/survivor/funding/provider/full B2/formal/final remain open. No formal status change. NextQ752.


F353 Q-S961-INT-745 and Q-S961-INT-750 bounded stability amendment adopted after original7/direct27 and correction15/direct13 authenticate, all literal forward/inverse edits and four complete diffs reproduce, four documentary ranges match and different affected pass2 reports0 defects,0 smells,0 nitpicks. Receipt .claude/scratch/S96.1-restart-20261116-1/F353-Q745-Q750-STABILITY-ROOT-ADOPTION-20261123.json. Strict B0, key/capacity and structural custody apply only while the prepared handback is live. Recompute actual shared old scalars under the same normalized mutex. After consumption/drop preserve real authenticated same-key later scalar demand with G zero, old base first, simultaneous own-B debit and no globally free credit. Actual owner/caller/demand/current Field/generation/lock/capacity/source, funding/provider/runtime/G3/G4/formal/final gates remain open. No source lease, whole-plan approval or formal status change. NextQ752.

## Q-S961-INT-752, remove the adoption mirror trailing blank line

The actual git diff --check gate identified a new blank line at EOF in .claude/plans/F-X353-design.md:2147 after Root mirrored the Q745/Q750 protocol. INT adopts removal of that trailing blank line, preserving all contract text and immutable evidence. Root applied the bounded whitespace correction. Recheck prose and diff before checkpoint. No product, formal status or acceptance change. NextQ753.

F353 bounded prepared reader/producer composition independently assessed at0 defects,0 smells,0 nitpicks after all87 ordinary members and147 immutable direct pins authenticate. The mutable plan pin remains historical. Report4a76aab7cc564bb394fc44ad2b9f8bc6a3d4750aaba1be7fb2d6e380ed0bdb58, Root full consumption receipt .claude/scratch/S96.1-restart-20261116-1/F353-COMPOSITION-ROOT-ADOPTION-20261123.json. Genuine F362 LOCAL and exact F331/F360 ancestry remain claim barriers. Actual caller/type/borrow/current owner/generation/capacity/demand/lock/source/funding/runtime/G3/G4/formal/final proofs remain open. No whole-plan approval, source lease or status change. NextQ753.

## Q-S961-INT-753, make the same-event semantic marker handoff production-capable

Source preparation found an exact missing callable at the adopted Q675 direct semantic-marker seam. Sole-plan lines3668-3684 require the same actual opening measurement for coverage without constructing the historical observer, yet name only a wider LegacyFormObservation::marker. Source189 text.rs15982-15990 opening and16089-16103 marker are inside the historical cfg(test) impl. The actual two direct semantic branches at23536-23563 and23722-23749 invoke that instance only under cfg(test). No concrete production coverage-only invocation or shared measurement/fanout ownership recipe is selected. Root inspected these exact frozen extents. No executed regression or inability claim beyond that boundary is inferred.

INT adopts a bounded exact production-capable same-event handoff amendment. Preserve actual old attribute selection, capture, marker append, source/event identity and geometry allocation schedule. Measure the actual event opening once and feed the real semantic marker and new collector without constructing or enabling historical state. When historical geometry is actually requested, reuse the same measured value for its old recording. Keep original cfg/model layouts and old controls, ordinary None and error/Pending order, one existing ledger and paid new metadata. Specify exact existing producer/callable operands and all affected cfg callers, with no second scan/capture/parser, fabricated observer, new public argument, forwarding-only wrapper or identity. A bounded normal and different review precede adoption and owner ACK. Source owner pauses only dependent marker edits and may continue independent resolver/seal work. Full source/runtime/funding/provider/B2/formal/final remain open. NextQ754.

## Q-S961-INT-754, preserve the Empty bookmark capture ordering

Q753 source-contract analysis found a distinct ordering error in the adopted Q675 prose at sole-plan3672. It describes both Start and Empty semantic-marker recording after successful old capture. Actual frozen Source189 text.rs23536-23559 captures Start raw before appending and observing the marker, while23730-23744 appends and observes Empty before the fallible capture_empty_element call. Moving that Empty capture earlier or publishing its staged metadata before whole old success would change the selected error and allocation schedule. Root has inspected both exact extents. No executed failure is claimed.

INT adopts preservation of the actual asymmetric branch order. The Q753 exact normal must name Start-after-capture versus Empty-before-capture staging explicitly. Empty marker metadata remains provisional, and a later actual old capture or paragraph Err discards it and wins. Complete scope/export is allowed only after the entire old paragraph Result succeeds, with earliest Pending preserved. No reorder, second capture, successful partial scope, original test change or new early Result. Include a genuine Empty late-capture-error discriminator as UNRUN until actual execution. Register this F346 remediation in S96.1. Independent affected review, Root adoption and owner ACK precede dependent source edits. Full source/runtime/funding/provider/B2/formal/final remain open. NextQ755.

## Q-S961-INT-755, correct the actual baseline source descriptors

Source preparation found inherited descriptive mismatches at .claude/scratch/F-X346-q675-actual-baseline-admission-run1-20261123/APPLIED-SOURCE-AUTH.json:29195 and:29259. The selected14 document/text images and hashes correctly identify the actual219 baseline with two new tests, and fresh_Rust_Cargo agrees. Their same_bytes_as_prior strings still identify older Source189 bytes. Root independently reproduced all14 actual image hashes and both prior-image differences. This is a source-receipt description defect, not changed code or failed runtime.

INT adopts removal of only those two stale descriptive keys in a separate corrected14 documentary view. Preserve immutable original receipts and every actual image, byte count, hash, fresh220 row and runtime result. Correction normal .claude/scratch/F-X346-q755-baseline-source-description-correction-20261124 retains exact edits,14 opaque image hash proofs and direct source-receipt pins. Different assessment and Root adoption precede treating that view as corrected authority. No baseline or executable is regenerated and no product/runtime/formal status changes. Register this F346 remediation in S96.1. NextQ756.

F346 Q-S961-INT-755 corrected source-descriptor view adopted after normal6/direct2 and literal forward/inverse authenticate, all14 original actual image identities remain unchanged and different review reports0 defects,0 smells,0 nitpicks. Receipt .claude/scratch/S96.1-restart-20261116-1/F346-Q755-ROOT-ADOPTION-20261124.json. Remove only two inherited same_bytes_as_prior claims from the separate corrected14 view. Actual219 images/fresh220/source/runtime receipts remain immutable. Main source/application/review/compiler/runtime/provider/full B2/formal/final gates remain open. Q753/Q754 marker handoff still pending. No formal status change. NextQ756.

F346 Q-S961-INT-753 and Q-S961-INT-754 bounded marker handoff adopted after normal10/direct27 and ten finite source extents authenticate, different pass1 reports0 defects,0 smells,0 nitpicks. Receipt .claude/scratch/S96.1-restart-20261116-1/F346-Q753-Q754-ROOT-ADOPTION-20261124.json. Re-home the substantive nongeneric opening kernel with exact old three Option projections. The same substantive free marker operation is production4/test6, with historical index/borrow cfg-only and current real ID+range census only. Preserve Start-after-capture versus Empty-before-capture staging and no export before whole old success. Additional38 proof and16 record work plus actual growth remain separate from every binding/root/end/census fee. Existing owner must ACK before dependent private source work. Actual source/application/review/compiler/runtime, Q732 generic bridge, canonical/typed/child and name/kind/lineage/funding/provider/full B2/formal/final remain open. No formal status change. NextQ756.

## Q-S961-INT-756, replace the unreachable Empty capture error obligation

Root inspected the exact concrete capture_empty_element path at frozen core raw_xml.rs479-483. It constructs quick_xml0.41 Writer<Vec<u8>>, emits Event::Empty and returns the buffer. The pinned Writer constructor120-131, event dispatch261-309 and write/write_wrapped311-332 route only to the installed toolchain Vec write_all implementation481-507, which extends and returns Ok. Thus the Q754 and Q753 TEST-MATRIX requested recoverable capture_empty_element Err fixture is not available on this selected concrete path. Old allocation/panic limits remain real and are not turned into a Result failure. This is an invented test-obligation defect, not an executed product failure.

INT adopts replacement of that exact unreachable fixture by source-backed proof of the actual Empty hook-before-capture allocation/order boundary and a genuine later reachable semantic paragraph error after staged marker work. Preserve the old Empty capture, copies and entire old Result schedule. Do not add a failing writer, purpose flag, semantic fault hook or fake allocation error just to satisfy the old prose. Original Q753/Q754 packets and reports stay immutable, with the affected test contract corrected in a separate normal and independently assessed before adoption. All reachable late old-error and no-partial-export obligations remain. Register this F346 remediation in S96.1. NextQ757.

## Q-S961-INT-757, prove the late error passes admission and reaches the marker

Source preparation found that its unrun late-error fixture is malformed unfinished-run XML. The new observing admission runs before the semantic paragraph, so that input may fail before any marker receipt. It cannot establish a staged late semantic error merely from Err. Root inspected frozen text.rs23706-23724 and33098-33125: a well-formed later commentRangeStart with a non-integer Word id reaches required_word_i32_attribute and its actual parse error when that semantic branch executes. Actual observing admission and same-instance marker reach must still be proved, not inferred from a separate parse.

INT adopts a discriminating own-test revision using genuine well-formed semantic failure and the real admission/read-output path. Preserve malformed XML only as accurately named admission-error coverage. The late case must establish actual admission success and the real prior marker or staged scope in that SAME parent read before the old integer error, while proving no successful export. Use actual substantive parser/collector interfaces and source-backed expected error. No fake Reader/marker/balance, new old-error hook, purpose flag or helper that only forwards. The exact primary input .claude/scratch/F-X346-q756-q757-late-error-inputs-20261124 supplies the functional boundary. Keep this case UNRUN and open until actual execution. New test-body changes receive independent source assessment before Root applies or compiles. Register this F346 remediation in S96.1. NextQ758.

F346 Q-S961-INT-756 and Q-S961-INT-757 bounded test-contract correction adopted after normal23/direct21 and four complete forward/inverse document equations with eight diffs authenticate, different pass1 reports0 defects,0 smells,0 nitpicks. Receipt .claude/scratch/S96.1-restart-20261116-1/F346-Q756-Q757-ROOT-ADOPTION-20261124.json. Preserve concrete Empty allocation/copy/OOM/panic/order, with no invented recoverable Vec-write fault. Genuine late-error evidence must use the same actually admitted parent read and real prior Empty ID/range, then reachable semantic error/no successful export. The bad-comment candidate and source remain UNRUN. Healthy Pending in that control does not prove earlier metadata Pending versus old Err. Kernel/fees/cfg/production unchanged. Actual source/review/compiler/runtime/funding/provider/full B2/formal/final remain open. No formal status change. NextQ758.

## Q-S961-INT-758, keep unused historical birth helpers test-only

Independent flat captured source pass1 found D1 at fixed text.rs17025/17109/17150/17164 and historical consumers17202/17246/17268/17851 in source316. Removing cfg(test) from the whole LegacyRunBirth impl promotes compose, boundary and range without actual production consumers. The current production route needs map_complete_range only. This is a static dead-code and historical-scope defect, not an executed compiler result. Report .claude/reviews/F-X346-flat-captured-profile-source-pass-1.md SHA2565272ab41f067e3ebb2ffd0240b251f6c5bca13a982c49575029b0f4620ccdda6.

INT adopts restoring test-only compilation for those three historical methods or their separate historical impl while leaving the actual production map_complete_range available. Preserve bodies, layouts and old call order. No lint allowance, artificial production call, wrapper or expanded feature. Separate retained repair and independent affected source assessment precede application and actual library/check/clippy gates. Register this F346 remediation in S96.1. NextQ759.

## Q-S961-INT-759, remove the unused scope identity allocation

Independent source pass1 found S1 at source316 fixed text.rs15721/15873/15877/15883/16535. LegacyMarkerScope allocates one byte and stores a zero solely so a later is_empty check can identify nonempty storage. No identity value/address comparison or actual scope join consumes it. Actual input pointer/length, content, completion and sibling custody carry the current bounded proofs. This is an unnecessary allocation/request/failure frontier, not implemented broader lineage.

INT adopts removing the sentinel field, allocation and is_empty check from this bounded profile. Preserve genuine current-input, missing-stage, actual End/whole-success, producer completeness and custody checks. Do not replace the allocation with an invented identity or default-true seal. Retain the selected bounded32-work root bookkeeping where actual scalar work remains. Omit only the future actual one-byte request when its allocation is removed, never refund or renew spent quota. Use revised actual metadata widths at real growth sites. Canonical/child lineage remains open until actual producers/consumers exist. Update own unrun expectations only where actual costs change, with no old-test edits or weakened semantic assertions. Separate retained repair and independent affected review precede application. Register this F346 remediation in S96.1. NextQ760.

## Q-S961-INT-760, align the current source descriptors with the Empty copy proof

Independent source pass1 found N1 at sealed source316 HND.md9 and SOURCE-CALLER-AND-OWNERSHIP.md29. These current descriptions still call Empty capture fallible despite the adopted Q756 concrete Writer<Vec> no-recoverable-IOError proof and corrected later semantic-error case. This is stale source-handoff wording.

INT adopts concrete Empty capture/copy wording in corrected current descriptor views, retaining real allocation/copy/OOM/panic limits and hook-before-copy order. Preserve immutable source316, original normals and ended reviews. Do not restore an impossible fault test. Correct both descriptors with the source repair, then independent affected reassessment must reach zero defects, smells and nitpicks before Root application. Register this F346 remediation in S96.1. NextQ761.

## Q-S961-INT-761, distinguish typed normal authorship from source implementation

INT found inaccurate provenance at .claude/reviews/F-X353-q694-q732-typed-binding-contract-pass-1.md:11. It names q655_q656_design_resume as the source and normal implementer. q655 authored the F353 typed-binding normal, whose implementation is still unperformed. The inspected F346 source316 was authored by cleanup78_inventory. Root supplied imprecise role wording in the review task, which caused this description. The independent reviewer did not author either item and the bounded semantic assessment is unchanged.

INT adopts a reviewer-authored provenance correction addendum that names the actual normal author, actual candidate source author and unimplemented typed-binding state separately. Preserve the original ended report/hash and no source/runtime claim. This is a bounded factual correction, not a confirmation review or new source assessment. Root will authenticate and consume the addendum before adopting the clean typed contract. Register this F353 documentation remediation in S96.1. No source, formal status or test outcome changes. NextQ762.

## Q-S961-INT-762, use stable cfg statements for the marker calls

Actual two-crate cargo check exits101 before any body execution. At actual text.rs25684 and25924, cfg(test) attributes on call-argument expressions produce E0658 and expression-removal errors, with E0061 extra-argument cascades at25680/25920. These are one implementation defect repeated at the two semantic-marker sites, not six separate causes. Diagnostic evidence is retained in .claude/scratch/F-X346-flat-captured-profile-run1-20261124/UNIQUE-COMPILER-MESSAGES.json. This is a compiler failure, not intended RED.

INT adopts stable cfg-gated whole statements/blocks for the production4/test6 calls. Prepare the genuine position/output once after existing guards and debits, then compile exactly one correct call for the build. Preserve cfg-only historical index/borrow, same marker, one kernel, payment, actual Start/Empty timing and public widths. No unstable feature flag, new purpose mode, wrapper, duplicate getter or operation. Retained repair and independent affected source review precede Root application and missing actual gates. Register this F346 remediation in S96.1. NextQ763.

## Q-S961-INT-763, inspect the real Field source in the standalone test

Actual check reports E0599 at actual text.rs37077 in an own new unrun test. Field has no source_map method, so that assertion cannot compile. No body, catalogue or baseline artifact was produced. This is a new test API-use defect, not a demonstrated production map regression.

INT adopts checking the same actual Field and its existing parsed-source representation or already existing accessor to assert that the standalone old map remains absent. Use actual private model definitions already in the retained T source. Do not invent a production getter, clone a source, fabricate a map or remove/weaken the assertion. Preserve input and other assertions. Separate retained source repair and independent assessment precede recheck. Register this F346 remediation in S96.1. NextQ764.

## Q-S961-INT-764, remove the unused mutable test birth binding

Actual check warns unused_mut at actual text.rs37256 in an own new unrun test: birth does not need mutable binding for its actual mapping call. This strict-gate finding is distinct from the compiler errors.

INT adopts removing only that unnecessary mut. Preserve the same real Reader-derived birth, input, mapping call and every assertion. No allowance, suppression, helper or production change. Include the exact own-test edit in the same retained repair and independent affected source assessment. Register this F346 remediation in S96.1. Actual check failed101 with14 emitted compiler messages, grouped into these three distinct causes. Clippy/LIB/catalogue/bodies were not run. NextQ765.

## Q-S961-INT-765, correct the storage excerpt endpoint metadata

Root independently reproduced the numbered typed-binding source exports and found one endpoint mismatch. The D-cursor-storage export contains actual lines3416 through3430, including its closing brace, while the source316 bridge INDEX and copied F353 SOURCE-INDEX label end_exclusive_line as3430. The correct exclusive endpoint is3431. F353 READ-ACCOUNT describes the same export as3416-3429. Every numbered source line matches the exact source image, and the other eight endpoints match. No getter/type/code or semantic authority changes.

INT adopts corrected descriptor views for the two index entries and the read-account range, preserving immutable original packets, all export bytes/source hashes and the independently clean contract. Root will retain the exact before/fixed equations and nine actual numbered-line comparisons, then obtain independent affected metadata assessment before typed-contract adoption. The extra line closes the already granted storage declaration, not an imported callee or added source body. No source/runtime or formal status claim follows. Register this F353 metadata remediation in S96.1. NextQ766.

## Q-S961-INT-766, describe the storage closing brace accurately

Independent Q765 correction pass1 found0 defects,0 smells,1 nitpick at the correction HND: the final storage export line3430 is a closing brace, not a blank line. Root generated that inaccurate description. The independent proof already records last_line_blank false, every exported source line matches and the corrected exclusive endpoint3431 remains correct.

INT adopts a separate exact corrected HND view and current shared wording that identifies the closing brace. Preserve original packets/reports, all actual export/source bytes and all endpoint equations. No source or contract semantics change. Affected independent metadata reassessment must close N1 before adoption. Register this F353 metadata remediation in S96.1. NextQ767.

F353 Q694/Q732 typed-binding contract adopted after normal10/direct20, Q765 correction16/direct3 and Q766 correction7/direct3 authenticate. Nine numbered exports match exact source and corrected endpoints. Different contract review and affected metadata pass2 report0 defects,0 smells,0 nitpicks. Q761 provenance addendum distinguishes authors and unimplemented typed source. Receipt .claude/scratch/S96.1-restart-20261116-1/F353-Q694-Q732-Q761-Q765-Q766-ROOT-ADOPTION-20261124.json. The fourth actual getter method-item field preserves guarded once32 debit, stored-input lifetime and missing-input-before-Reader order. Getter/Q746/public widths unchanged. Actual source/cfg/caller/borrow/two-reader/runtime/funding/provider/F362 LOCAL/full-plan/formal/final remain open. No source lease or status approval. NextQ767.

## Q-S961-INT-767 to Q-S961-INT-780, satisfy the strict guard and optional-closure gate

Actual epoch2 two-crate check passes0 with zero compiler messages. Strict clippy exits101 with26 emitted messages, representing the following14 unique primary source findings. LIB/catalogue/bodies were not run and no new executable was saved. This is strict feedback, not semantic RED.

| Remediation story | Actual text.rs line | Lint |
| --- | --- | --- |
| Q-S961-INT-767 | 13377 | clippy::collapsible_if |
| Q-S961-INT-768 | 13397 | clippy::collapsible_if |
| Q-S961-INT-769 | 13458 | clippy::collapsible_if |
| Q-S961-INT-770 | 13478 | clippy::collapsible_if |
| Q-S961-INT-771 | 13653 | clippy::collapsible_if |
| Q-S961-INT-772 | 13654 | clippy::collapsible_if |
| Q-S961-INT-773 | 15746 | clippy::collapsible_if |
| Q-S961-INT-774 | 16641 | clippy::question_mark |
| Q-S961-INT-775 | 16693 | clippy::question_mark |
| Q-S961-INT-776 | 16695 | clippy::question_mark |
| Q-S961-INT-777 | 18152 | clippy::collapsible_if |
| Q-S961-INT-778 | 36777 | clippy::collapsible_if |
| Q-S961-INT-779 | 25662 | clippy::collapsible_if |
| Q-S961-INT-780 | 25905 | clippy::collapsible_if |

INT adopts the smallest guard normalization for each collapsible_if site, using stable let chains and the same left-to-right short-circuit order. The two overlapping13653/13654 diagnostics may be resolved by one exact chain. Preserve real pending/exhaustion checks and debits before Reader observations, metadata, field or physical mutations. Historical-only calls stay cfg(test) with the same early-Pending guard and prod4/test6 syntax. No eager helper, extra getter, moved debit or lint suppression.

For each question_mark site, replace only the existing Option-returning let-else None with its equivalent question mark inside that SAME optional-resolution closure. Do not move it to a semantic Result owner or change unproved-geometry/Pending/old-error priority. No new error or healthy-zero conversion. Preserve every source/model/cfg/public width and original test body. New32 tests and prior compiler fixes remain unchanged.

Register each row as an S96.1 F346 remediation and adopt the common matching recommendation for that row. Separate retained source repair and different affected review precede Root application and affected gates. Check0 remains actual epoch2 evidence only, strict clippy/LIB/bodies/funding/provider/full B2/formal/final remain open. NextQ781.

F346 Q-S961-INT-767 to Q-S961-INT-780 strict guard repair adopted after all21 members,7 direct pins,13 literal forward/inverse edits and six complete actual219 application diff equations authenticate. Independent source pass4 reports0 defects,0 smells,0 nitpicks, SHA256ab4b00af91c37b0465d612a532ecccc43758ee6fc684252da71b5c2826c20e56. Root consumed the full report and applied only T, now62eb3384609af3330d5cda6c04f6f4bda87d33e5285994dfb5caf556f2c615c3, with actual metadata5567/RustCargo220/14 exact. Epoch3 actual CHECK0 and strict CLIPPY0 with zero messages. LIB is active and all32 bodies remain UNRUN. Receipt .claude/scratch/S96.1-restart-20261116-1/F346-Q767-Q780-ROOT-ADOPTION-20261124.json. Old tests, new tests, guard/payment order and Option ownership remain unchanged. Broader source/runtime/funding/provider/B2/formal/final gates remain open. No formal status change. NextQ781.

## Q-S961-INT-781, include actual semantic markers in the captured ID census

Actual focused epoch3 BODY-13 executes text::tests::legacy_coverage_actual_semantic_markers_join_captured_id_census and fails at current retained text.rs:36978 because the returned positions is None where this adopted bounded complete-domain case requires Some. The old paragraph call succeeds first. Evidence .claude/scratch/F-X346-flat-captured-profile-run3-20261124/BODY-13.stderr and BODY-13-RESULT.json binds the failure to actually applied T62eb3384609af3330d5cda6c04f6f4bda87d33e5285994dfb5caf556f2c615c3. This is a failed fixed-source test, not qualified semantic RED or a passing provider gate.

INT adopts tracing and repairing the real first missing or unavailable boundary while preserving this exact criterion and every original/new test. Diagnose actual admission, ingress, physical capture, selected source, sibling custody, full census and final completion through their same real read and one ledger. Do not infer one shared cause from matching None outputs. No quota increase or renewal, fabricated proof, identity, scope, replacement input, healthy-zero conversion, widened grammar, old-error change or assertion weakening. A concrete cited normal recommendation must be adopted before source edits, followed by retained forward/inverse repair, independent affected review and actual focused gates. Register this F346 remediation in S96.1. Broader source/runtime/funding/provider/B2/formal/final remain open.

## Q-S961-INT-782, keep actual sibling member domains complete

Actual focused epoch3 BODY-15 executes text::tests::legacy_coverage_equal_local_keys_remain_in_actual_sibling_domains and fails at current retained text.rs:37040 because the returned positions is None where this adopted bounded complete-domain case requires Some. The old paragraph call succeeds first. Evidence .claude/scratch/F-X346-flat-captured-profile-run3-20261124/BODY-15.stderr and BODY-15-RESULT.json binds the failure to actually applied T62eb3384609af3330d5cda6c04f6f4bda87d33e5285994dfb5caf556f2c615c3. This is a failed fixed-source test, not qualified semantic RED or a passing provider gate.

INT adopts tracing and repairing the real first missing or unavailable boundary while preserving this exact criterion and every original/new test. Diagnose actual admission, ingress, physical capture, selected source, sibling custody, full census and final completion through their same real read and one ledger. Do not infer one shared cause from matching None outputs. No quota increase or renewal, fabricated proof, identity, scope, replacement input, healthy-zero conversion, widened grammar, old-error change or assertion weakening. A concrete cited normal recommendation must be adopted before source edits, followed by retained forward/inverse repair, independent affected review and actual focused gates. Register this F346 remediation in S96.1. Broader source/runtime/funding/provider/B2/formal/final remain open.

## Q-S961-INT-783, retain complete members from a classified member-only source

Actual focused epoch3 BODY-16 executes text::tests::legacy_coverage_member_only_source_still_affects_full_id_census and fails at current retained text.rs:37053 because the returned positions is None where this adopted bounded complete-domain case requires Some. The old paragraph call succeeds first. Evidence .claude/scratch/F-X346-flat-captured-profile-run3-20261124/BODY-16.stderr and BODY-16-RESULT.json binds the failure to actually applied T62eb3384609af3330d5cda6c04f6f4bda87d33e5285994dfb5caf556f2c615c3. This is a failed fixed-source test, not qualified semantic RED or a passing provider gate.

INT adopts tracing and repairing the real first missing or unavailable boundary while preserving this exact criterion and every original/new test. Diagnose actual admission, ingress, physical capture, selected source, sibling custody, full census and final completion through their same real read and one ledger. Do not infer one shared cause from matching None outputs. No quota increase or renewal, fabricated proof, identity, scope, replacement input, healthy-zero conversion, widened grammar, old-error change or assertion weakening. A concrete cited normal recommendation must be adopted before source edits, followed by retained forward/inverse repair, independent affected review and actual focused gates. Register this F346 remediation in S96.1. Broader source/runtime/funding/provider/B2/formal/final remain open.

## Q-S961-INT-784, publish the actual flat captured owned row

Actual focused epoch3 BODY-17 executes text::tests::legacy_coverage_flat_captured_source_publishes_actual_owned_row and fails at current retained text.rs:37062 because the returned positions is None where this adopted bounded complete-domain case requires Some. The old paragraph call succeeds first. Evidence .claude/scratch/F-X346-flat-captured-profile-run3-20261124/BODY-17.stderr and BODY-17-RESULT.json binds the failure to actually applied T62eb3384609af3330d5cda6c04f6f4bda87d33e5285994dfb5caf556f2c615c3. This is a failed fixed-source test, not qualified semantic RED or a passing provider gate.

INT adopts tracing and repairing the real first missing or unavailable boundary while preserving this exact criterion and every original/new test. Diagnose actual admission, ingress, physical capture, selected source, sibling custody, full census and final completion through their same real read and one ledger. Do not infer one shared cause from matching None outputs. No quota increase or renewal, fabricated proof, identity, scope, replacement input, healthy-zero conversion, widened grammar, old-error change or assertion weakening. A concrete cited normal recommendation must be adopted before source edits, followed by retained forward/inverse repair, independent affected review and actual focused gates. Register this F346 remediation in S96.1. Broader source/runtime/funding/provider/B2/formal/final remain open.

## Q-S961-INT-785, include the actual extra member in the complete ID census

Actual focused epoch3 BODY-18 executes text::tests::legacy_coverage_full_id_census_sees_actual_extra_member and fails at current retained text.rs:37093 because the returned positions is None where this adopted bounded complete-domain case requires Some. The old paragraph call succeeds first. Evidence .claude/scratch/F-X346-flat-captured-profile-run3-20261124/BODY-18.stderr and BODY-18-RESULT.json binds the failure to actually applied T62eb3384609af3330d5cda6c04f6f4bda87d33e5285994dfb5caf556f2c615c3. This is a failed fixed-source test, not qualified semantic RED or a passing provider gate.

INT adopts tracing and repairing the real first missing or unavailable boundary while preserving this exact criterion and every original/new test. Diagnose actual admission, ingress, physical capture, selected source, sibling custody, full census and final completion through their same real read and one ledger. Do not infer one shared cause from matching None outputs. No quota increase or renewal, fabricated proof, identity, scope, replacement input, healthy-zero conversion, widened grammar, old-error change or assertion weakening. A concrete cited normal recommendation must be adopted before source edits, followed by retained forward/inverse repair, independent affected review and actual focused gates. Register this F346 remediation in S96.1. Broader source/runtime/funding/provider/B2/formal/final remain open.

Actual epoch3 totals are32 exact test commands,27 pass,5 fail and0 ignored. The two catalogues contain53 core and1430 lower tests. CHECK, strict CLIPPY and both-package LIB compilation each pass0 with zero diagnostics. Saved master221 and post-body metadata5567/RustCargo220/selected14 remain exact. No formal status change. NextQ786.

F346 Q-S961-INT-781 to Q-S961-INT-785 exact containment repair direction adopted by INT from retained strict T producer16382-16389 and resolver16605-16608. The producer sets query.field to the actual completed Begin-through-End range and source.component to its enclosing captured component. The resolver currently requires the reverse containment. Replace only that reversed relation with component.start <= query.field.start and query.field.end <= component.end. Preserve component.start <= component.end and the existing field-in-paragraph bounds, and explicitly retain component within scope.content as well. Keep the same paid64 guard before these scalar checks and every later input, name, member, ID and whitespace check unchanged. No new producer, quota, identity, wrapper, scan or test edit. Earlier dynamic exits and the shared cause of all five None results remain unproved until actual rerun. The normal owner may now ACK and prepare this one retained source repair with full forward/inverse and actual221 virtual equations. Independent affected source pass5 precedes Root application. All32 test bodies and protected old tails stay exact. No formal status change. NextQ786.

F346 Q-S961-INT-781 to Q-S961-INT-785 bounded containment repair adopted after normal18/direct14 and source21/direct7 authenticate, exact one-block forward/inverse and six full actual219 diff equations reproduce. Independent source pass5 reports0 defects,0 smells,0 nitpicks, SHA256065a1f56ad90e17d33b96f01a1b137eeaf5a5f48c2e86bac7cb9af81fb94e268. Actual epoch4 CHECK/strict CLIPPY/LIB all pass0 with zero diagnostics. All32 unchanged focused tests execute and pass,0 failures and0 ignored, including all five earlier failures and their later assertions. Independent runtime pass2 reports0 defects,0 smells,0 nitpicks, SHA2566a4ba8a35c6f0a5ed800ebf668321649bca8976af95eaf6f732f25c1c3a0876a. Root consumed both full reports and adopts only this strict captured external-BeforeRun/AfterRun profile evidence. Current T11cefdb85b292d5d9fbb416f611c47aabcc9fa9235473cbb2322b1963f082763 and actual metadata5567/RustCargo220/selected14 remain exact after bodies. Saved master222 and restore overlay are durable. Receipt .claude/scratch/S96.1-restart-20261116-1/F346-Q781-Q785-ROOT-ADOPTION-20261124.json. Historical five failures remain immutable. No original-story RED, full feature approval or formal status change is claimed. Canonical/typed/child/lineage/generic, earlier metadata Pending, late factory, full funding/provider/B2, Native/Word/hash49/formal/final gates remain open. NextQ786.

F346 same-profile kind/name evidence plan adopted after normal15/direct4 and all nine numbered source extents authenticate. Independent contract pass1 reports0 defects,0 smells,0 nitpicks, SHA2561178fb13a08229ddde26fd7270fa9e2be48ac84fc9df749dfc428f9a9b6edda1. Root consumed the full proposal, primary excerpts and review. Receipt .claude/scratch/S96.1-restart-20261116-1/F346-KIND-NAME-CONTRACT-ROOT-ADOPTION-20261124.json. Authorize only nine distinct same-instance tests in the existing T module for TextInput/CheckBox/DropDownList crossed with named/absent/empty names. Inspect actual retained Field metadata/current metadata value/choices and reset default, ParsedSimple/receiptNone, original field/name bounds and real quoted empty point, with Owned named versus Unpaired absent/empty. Text current metadata empty/reset Seed, checkbox false/reset true, dropdown1/reset0. All nine remain UNRUN. No production defect/change, new producer, quota or grammar is presumed. Preserve existing436 bodies/current32 selected tests/old416 and all other13 source images. Owner ACK and separate retained test addition receive different affected source review before Root applies or executes. Canonical/typed/child/fullQ675/provider/F362LOCAL/F353 generic/Native/formal/final barriers remain open. No formal status change. NextQ786.

## Q-S961-INT-786, use the actual empty point directly in the new controls

Root retained-source preflight found the same redundant identity operation in the three new empty-name assertions at .claude/scratch/F-X346-kind-name-controls-source-20261124/fixed/text.rs:37165,37278,37391. Each expects value_start..value_start +0. The genuine quoted point is already value_start, so the addition obscures an otherwise exact q..q witness. This is a static test-source nitpick. The candidate is unapplied, uncompiled and unrun, and no actual clippy failure is claimed.

INT adopts replacing only the three range ends with value_start. Keep the same actual quoted point calculation, range equality, Some empty versus None distinction, empty bytes, Unpaired relation and every metadata/default/source assertion. No production change or weakened assertion. The sealed23-member candidate stays immutable. After independent source pass1 ends, use a separate retained three-edit repair with full forward/inverse and test preservation, then independent affected source reassessment to0 defects,0 smells,0 nitpicks before application. Register this F346 remediation in S96.1. No formal status change or new runtime claim. NextQ787.

F346 same-profile kind/name matrix and Q-S961-INT-786 adopted after normal15, original test source23 and static repair19 authenticate. Immutable direct pins match, and the normal historical documentary plan pin remains an exact current-plan prefix after Root metadata appends. Root reproduced insertion recovery, three full hash-chain edits/inverses and application diff equations. Independent source pass2 reports0 defects,0 smells,0 nitpicks, SHA2566aa89710a69c6e84e2cbc659f348d253db1691351e60b65edd381788ec243e0c. Actual kind/name run1 CHECK/strict CLIPPY/LIB all pass0 with zero diagnostics. All41 exact cases execute and pass,0 failures and0 ignored, comprising prior32 rerun and all9 kinds/names. Independent runtime pass1 reports0 defects,0 smells,0 nitpicks, SHA2564ca8a85188c5ab1fe5b345702a597898308a31cc523463a8ad7f4066bd4ce1d5. Root consumed both full reports. The nine cases verify same returned Field metadata/value/choices/reset, ParsedSimple/receiptNone and real original row/name coordinates, including three genuine quoted empty points. Named remains Owned, absent/empty Unpaired. Production and all436 existing bodies remain unchanged. Current Td970145c9474b51fc8a70f2d42fa5ec86271a7f5fe242f87bb74f63a09c4f0f8, post-body metadata5567/RustCargo220/selected14 and savedmaster223 remain exact. Receipt .claude/scratch/S96.1-restart-20261116-1/F346-KIND-NAME-Q786-ROOT-ADOPTION-20261124.json. Adopt only bounded strict-profile evidence. No invented RED, production behavior change, public Text display/setter result or full feature approval. Nonempty/canonical/typed/child/general named-intrinsic/fullQ675, funding/provider/F362LOCAL/F353generic/Native/Word/hash49/formal/final remain open. No formal status change. NextQ787.

## Q-S961-INT-787, close delegated cached-text completion before source work

Independent nonempty-result contract pass1 found1 defect,0 smells,0 nitpicks. D1 cites .claude/scratch/F-X346-nonempty-result-next-step-design-20261124/PROPOSAL.md:18 and completion claims22/24. The real Text/DeletedText handlers delegate to Reader::read_text, whose locked0.41.0 implementation consumes nested events internally and returns their raw interior markup. The outer RunChildPlan action and absence of a constructed typed Field cannot certify NoOwn/NoMarkers for that consumed subtree. Raw is also the fallback for unrecognized Word/non-Word children. Report .claude/reviews/F-X346-nonempty-result-contract-pass-1.md SHA25619f3d9cf4ba1b8c9b276d35f1c195c1e85ef19e2cda14330c04fb40de3fdb3cc. This is a design defect, not an executed product failure. All prospective nonempty cases remain UNRUN.

INT adopts a separate minimal conservative amendment using the actual encoded BytesText span already returned by the same old delegated read. Preserve the old read, decoder, scalar construction and semantic error/allocation schedule. Only when observation is Some, debit the actual span byte length before one bounded metadata inspection. A span containing literal less-than markup remains Unavailable. Absence of that byte in the actual encoded span can certify no hidden element markup for the selected Text/DeletedText route, while escaped less-than remains ordinary text. No decoded-string substitution, new source read, copy, parser, replay or fixture-supplied proof. A failed debit sets sticky exhaustion/unavailable and skips the inspection while old parsing continues.

Explicitly amend only the previous prospective no-added-byte-visit selection with this one paid visit of the already returned span. Keep the original capped ledger and all fixed fees, with no quota increase or refund. Define an exhaustive conservative run-action table. Raw and every unproved delegated route remain Unavailable, and no typed-Field absence is a completion witness. Any additional primitive admission needs its own actual event/leaf proof. Require genuine selected-run completion and parent result custody before Complete. Retain both gate repairs, full-parent debt for Unavailable/unresolved Deferred, independent physical members, old Result/first Pending priorities and ordinary None inertness.

Add same-operation nested-consumption discriminators with old semantic behavior/source preserved and unavailable coverage, alongside the mandatory plain Shown positive, unsupported-property case and real later parent old error. Preserve original16 and supplements15/6 and the ended review. A separate corrected normal, independent affected contract review and Root adoption precede any source lease. Content-control and D2 finalNone permissions remain conditional and unused. Register this F346 remediation in S96.1. No formal status change. NextQ788.

F346 Q-S961-INT-787 corrected nonempty-result contract adopted after normal11/direct26, seven whole-document forward/inverse equations and full diff pair authenticate. Independent contract pass2 reports0 defects,0 smells,0 nitpicks, SHA256de57eedb93da9685a5a32a1f32a3e29cab33ef46c37ca54886149a2e07a7b7b1. Root consumed the complete successor proposal and report. Root current lower-crate literal/symbol census covers27 Rust files and identifies6 existing raw calls,3 property calls and3 stage initializers, with unrelated CT_RPr/CT_PPr methods explicitly excluded. Source must preserve that union and actual production/test compilation closure. Receipt .claude/scratch/S96.1-restart-20261116-1/F346-Q787-NONEMPTY-CONTRACT-ROOT-ADOPTION-20261124.json. Select only the paid actual encoded-span witness, conservative action table, actual runEnd and old success handback, owned existing-stage result scalar, both empty-gate repairs and required full-parent debt. Fixed charges remain plus actual span length before inspection. No new parser, copy, grant, quota, public width, trait, generic or model. D2 and content-control finalNone permissions are reserved for the sole retained source phase, with old tests/assertions/semantics otherwise protected. Every prospective nonempty case remains UNRUN. This is bounded design feasibility, not formal F346 approval or provider completion. FullQ675/canonical/typed/child/F362LOCAL/F353generic/funding/Native/formal/final remain open. No formal status change. NextQ788.

## Q-S961-INT-788, correct the retained source handoff reference

Independent F346 nonempty-result source pass1 reports 0 defects, 0 smells and 1 nitpick. N1 cites .claude/scratch/F-X346-nonempty-result-source-20261124/HND.md:11. The literal 30-edit record is SOURCE-EDITS.json. PROOF.json contains its summary and recovery claims. Report .claude/reviews/F-X346-nonempty-result-source-pass-1.md, SHA256 aaa421d275a400783932ae84ee2c2f9384324c2fc4f1d5dfae77b2d539adae0b.

INT adopts a separate immutable documentary successor correcting that sentence only. Preserve the original33-member packet and all source, tests, equations and prior evidence. Require independent affected pass2 to reach 0 defects, 0 smells and 0 nitpicks before Root applies the source. This is a bounded F346 remediation, with no formal status change. Actual Tree1 remains Td970/master223 with 41 focused prior-source passes. Candidate47 controls and compiler gates remain unrun. NextQ789.

F346 nonempty-result retained source and Q-S961-INT-788 documentary correction are adopted after Root authenticated original33/direct32/30 forward-inverse edits/12 diffs/old445 module/virtual5567-220-14 and correction9/direct3/one literal edit/full inverse/diff pair. Independent source pass1 found no code defects or smells. Affected pass2 resolves the handoff nit with 0 defects, 0 smells and 0 nitpicks, SHA256 5af330aafbe31ddbfaf6172c962559f125533f40f5e78b7c233c3ab66a6f6074. Source T9bba/D7f321/CC0ba46 is selected for guarded Root application to Tree1. Root alone owns sequential scoped CHECK, strict CLIPPY, LIB compile, catalogues and exact controls. The candidate47 and both directly affected existing D companion tests remain unrun. Preserve actual old semantics and report real failures without invented RED credit. This is a bounded feasibility lease, not formal story approval or provider completion. All broader gates remain open. NextQ789.

## Q-S961-INT-789, retain genuine sibling evidence for nested Text

Actual F346 nonempty-result run1 body44 fails at crates/rdocx-oxml/src/text.rs:37380, expecting the same operation to preserve independent captured siblings. The preceding same-operation old semantic success, original source/cache/scalar, metadata/reset, healthy Pending/budget, parent End and required unavailable-debt assertions passed. Actual stdout, stderr, command and result are retained in .claude/scratch/F-X346-nonempty-result-run1-20261124/BODY-44 records. This is an actual failed new control, not inferred success or original-story RED credit.

INT adopts precise frozen-source diagnosis of the real captured-member path before any repair. Preserve all input/assertion and actual failure evidence. Distinguish genuine unavailable census from a missing supported independent prefix-member handback. Do not remove the discriminator, force publication, invent a successful prefix or broaden producer credit. A separate retained repair and independent affected source review must precede actual reapplication. All current-source qualification remains incomplete. Formal status unchanged.

## Q-S961-INT-790, retain genuine sibling evidence for nested DeletedText

Actual F346 nonempty-result run1 body45 fails at crates/rdocx-oxml/src/text.rs:37459, expecting the same operation to preserve independent captured siblings. The preceding same-operation old semantic success, original source/cache/scalar, metadata/reset, healthy Pending/budget, parent End and required unavailable-debt assertions passed. Actual stdout, stderr, command and result are retained in .claude/scratch/F-X346-nonempty-result-run1-20261124/BODY-45 records. This is an actual failed new control, not inferred success or original-story RED credit.

INT adopts precise frozen-source diagnosis of the real captured-member path before any repair. Preserve all input/assertion and actual failure evidence. Distinguish genuine unavailable census from a missing supported independent prefix-member handback. Do not remove the discriminator, force publication, invent a successful prefix or broaden producer credit. A separate retained repair and independent affected source review must precede actual reapplication. All current-source qualification remains incomplete. Formal status unchanged.

NextQ791. Actual run1: CHECK, strict CLIPPY and LIB compile all exit0 with zero diagnostics. Catalogues core53/lower1445. Exact49 controls:47 PASS,2 FAIL,0 ignored. Saved lower224, source T9bba/D7f321/CC0ba46 with final5567/220/14 guard exact. Broader gates remain open.

## Q-S961-INT-791, reconcile the adopted F393 R1 review status

Normal documentary readiness reconciliation found a stale assessment-pending phrase in .claude/scratch/S96.1-run.json under continuation_20261120_current/F393_Q414_runtime/status. The adjacent runtime_review and the existing F393 plan/progress already record independent runtime pass2 as fully read and adopted. Evidence .claude/scratch/F-X393-readiness-reconciliation-20261124/READINESS.md, with input identities retained in its packet. INT adopts changing only that stale status phrase to reflect adopted bounded before-state RED, preserving all original outcomes, identities and remaining fixed-source/LOCAL debt. No repeat review or Native execution is required to obtain already recorded evidence.

F393 has an approved contract and adopted bounded R1 before-state RED. It remains pending, unclaimed, unimplemented and unintegrated. The global draft-design barrier, current Base/source and F331 ancestry revalidation, exclusive claim, fixed R1-R6 and genuine integrated LOCAL remain required before F362 can consume this provider. No product-source, formal status or dependency completion changed. Independent bounded metadata review will assess this correction. NextQ792.

F346 actual nonempty-result run1 evidence is adopted as incomplete after Root full report consumption and sealed228-member authentication. Independent runtime pass1 confirms all49 exact commands:47 PASS,2 FAIL,0 ignored, with candidate47 having45 PASS and2 FAIL plus both affected D companions passing. Three scoped gates pass with zero diagnostics. Report .claude/reviews/F-X346-nonempty-result-runtime-pass-1.md SHA256 639c583d33ceb8fb6ce4f75a9243167ddb926744fee7cb30885c153094270227. No additional findings. Q789/Q790 retain their actual failed frontiers and unvisited later sibling/debt assertions. The two passed positive fixtures, rPr unsupported-debt case and real same-read later error are qualified only within their exact criteria. Current-source aggregate qualification and all broader gates remain open. Normal causal diagnosis is separate.

Q791 metadata correction is independently reviewed with 0 defects, 0 smells and 0 nitpicks. Root fully consumed .claude/reviews/F-X393-q791-status-metadata-pass-1.md, SHA256 70525d52fdf4f4792ad9083363b593e2f4f8b5e2a272fd43ba094c6d615682f3, and adopts only the corrected bounded R1 review status. All fixed implementation, global draft barrier, claim, ancestry, integrated LOCAL and F362 dependency gates remain open. No formal status change or runtime occurred.

Q789/Q790 normal diagnosis30/direct14/13 numbered frozen-source exports and unchanged physical-method equations are Root authenticated and fully consumed. Independent nested-fixture contract pass1 reports 0 defects, 0 smells and 0 nitpicks, SHA256 d1df477047acd8027fb2a657846b654c61c1cd1802ebc4ea7a127e99b7e79d6b. Root adopts the declared test-only successor: replace the two new nested payloads with canonical <w:b>Shown</w:b> under the existing scope and update only matching old scalar/cache/current literals. Preserve every assertion and all production. The original local declaration causes a definite earlier physical-census incompatibility, so the prior semantic success does not credit the optional span observer. Do not fabricate a first dynamic trace or salvage a prefix-only census. Foreign local-declaration and general namespace coverage remain open. Authorize one retained T test-only source writer, then independent affected source review before actual application. Actual successor admission, packet/observer/sibling custody and full-parent unavailable criteria remain unrun. NextQ792.

Q789/Q790 retained test-only repair15/direct9/two literal forward-inverse equations/four complete diffs and source/roster protection are Root authenticated. Root fully read independent sourcepass3 with 0 defects, 0 smells and 0 nitpicks, SHA256 fa2408dfc06ab531acc4ed5af8f84a308b6bc1adfcece1a51f70e887e33c5c6c, and adopts fixed T8088 for guarded actual application. Production and all assertions remain unchanged. Root owns scoped gates and fresh49 exact controls. Actual repaired admission/packet/observer/sibling and unavailable-parent outcomes remain pending until execution. Original failed foreign-declaration epoch and all broader debt are preserved. No formal status change.

F346 bounded nonempty-result profile and Q789/Q790 two-fixture qualifiers are adopted after Root authenticated all228 actual run2 members and fully consumed independent runtimepass2. All49 exact commands pass, with0 failures and0 ignored, comprising prior41, all6 new controls and2 affected D companions. CHECK, strict CLIPPY and LIB compile pass with zero diagnostics, catalogues core53/lower1445, current T8088/D7f321/CC0ba46 and metadata5567/RustCargo220/selected14 post-body guard exact. Saved lower225 SHA256 740d2bf672455bfd5bccb606ff0488a012617e5015b6c158f0793480ead3b832. Independent report .claude/reviews/F-X346-nonempty-result-runtime-pass-2.md SHA256 0f4de9054a516c241a6dfdc3afb6dbb172be338544bc11bbbe15cf112eef68f7 reports0 defects,0 smells,0 nitpicks.

Both repaired canonical nested controls now complete actual retained sibling lookup, queryNone, Complete two-member census and unavailable final parent after the same old scalar/cache/source/metadata assertions. Plain Shown, escaped less-than, retained rPr debt and actual same-read late error also pass. Original foreign-declaration failed epoch remains immutable and its namespace domain remains open. No production namespace relaxation or original-story RED is inferred. This is finite lower-profile qualification, not formal F346 approval, integrated provider completion or full-suite evidence. Full canonical/typed/child/general named-intrinsic/Q675, first-Pending all-frontier priority, F353 generic input, F362 LOCAL, funding, Native, Word, hash49 and final gates remain open. Receipt .claude/scratch/S96.1-restart-20261116-1/F346-NONEMPTY-RUN2-ROOT-ADOPTION-20261124.json. No formal status change. NextQ792.

F346 one prospective Raw-result control is selected after Root authenticated normal14/direct5/seven exact current8088 excerpts and fully read its proposal and independent contract pass1. Report .claude/reviews/F-X346-raw-result-control-contract-pass-1.md SHA256 c60b1dc3f5ae26c86ae432bc18cb9b818cd0d9b7bef4c6ad7e516ea9b88bec83 reports0 defects,0 smells,0 nitpicks. Use one genuine admitted operation with result <w:r><w:opaque/></w:r>, actual retained raw child and empty modeled content/cache/current Text, reset Seed, exact original source and real captured siblings with queryNone, Complete two-member census and unavailable final parent. Empty content is not a completeness certificate. Production and current49 tests stay exact. Authorize only one test insertion in the existing T module, followed by independent affected source assessment. All prospective outcomes remain unrun. No new defect or production expansion is asserted. General namespace/canonical/typed/child/Q675/provider/LOCAL/funding/formal/final remain open. NextQ792.

F-X359 formal design approval recorded on 2026-11-24 under the standing INT ruling. The exact prior sole plan10be6687 is the independently reconciled ready contract. Root consumed the governing main contract and existing local-closure/current-plan-reconciliation reports. Current F343/F366/F371 providers are done. Only approval metadata changes, with all A/P/B criteria, historical bytes, dependencies, implementation/LOCAL and final gates preserved. F359 is approved, unclaimed and unimplemented. The remaining13 draft plans still bar new product implementation. No integration total or completion changes. Required status-policy run and metadata checks follow.

Required post-approval policy suite completed on2026-11-24:256 tests,2 skipped,7 environment errors,0 assertion failures, exit1. Process-inspection permission and network DNS restrictions keep the required gate unpassed. Actual logs and classification are retained in .claude/scratch/S96.1-restart-20261116-1/F359-DESIGN-APPROVAL-20261124. No broader process access, test waiver, source repair or green policy claim is selected. Design approval does not authorize a claim or clear the remaining sprint draft barrier.

F346 paired Raw controls are selected for one compile batch after Root authenticated normal12/direct5/five exact current8088 excerpts and fully read its proposal and independent paired-contract pass1. Report .claude/reviews/F-X346-paired-raw-control-contract-pass-1.md SHA256 7b92493485bea2501da7987e37b9be4a8e52c9962e5569c3db658093dc6c4d73 reports0 defects,0 smells,0 nitpicks. Preserve the reviewed EmptyRaw insertion from source17 and add the genuine Started opaque subtree companion against actual225, with all original source/cache/current/reset/raw-retention and captured-sibling/final-debt assertions. Root also fully consumed EmptyRaw sourcepass1 07a77eea3c1f3335cf41a196cdf768533957a6750514b4ce94bb49906ae9bab0 and authenticated17/direct9/literal inverse/insertion removal/four diffs. That intermediate image stays unapplied and uncompiled. Authorize only the combined retained two-test source in the existing T module, preserving production, current49 and all451 old T bodies plus other13 images. Independent affected source assessment precedes the single scoped compile and prospective51 exact controls. All new Raw outcomes remain unrun. No production or broader-domain credit.

F359 approval metadata is independently assessed with0 defects,0 smells,0 nitpicks. Root fully consumed .claude/reviews/F-X359-design-approval-metadata-pass-1.md SHA256 3006b06c2c679e56f2a87b2a16a4b08bd82e4b9612fcc2f422b10a99ae5ec5d7 and adopts its bounded consistency result. The report ended before the later terminal policy receipt and does not claim policy success. Root retains the actual later exit1/256 tests/7 environment errors/2 skips/0 assertion failures as an unpassed required gate. F359 stays design-approved and unclaimed, with no implementation, LOCAL, integration or global draft-gate clearance. Formal112 states now42 completed,28 reviewed,20 approved,13 draft,6 pending,2 running,1 blocked. Integrations remain70.

F346 final paired Raw source19/direct13/two forward-inverse chains/exact Raw1 graft/two insertion removals/four diffs/roster protection are Root authenticated. Root fully read independent paired-source pass1 with0 defects,0 smells,0 nitpicks, SHA256 70a7add4e083f8764de1ae69cb843ffb3bf024d863a2c9289b92dd65bf5fc6c0, and selects final T4515 for guarded application after cleanup99. The intermediate EmptyRaw image remains unapplied and uncompiled. Production and all451 prior T bodies/current49 controls and other13 source images stay exact. Root owns one scoped CHECK/strict CLIPPY/LIB compile batch and prospective51 exact controls with own catalogues and saved artifact. All candidate outcomes remain unrun until actual execution. This is finite test qualification only, with all broader producer, namespace, provider, formal and final gates open.

F346 paired Raw controls are adopted after Root authenticated all236 actual run members and fully read independent paired runtimepass1. Report .claude/reviews/F-X346-paired-raw-control-runtime-pass-1.md SHA256 8ee7f8e3e6211edfe7bd5d9ed5c55dca2777d51d1d85b72e22df4603144ecf40 reports0 defects,0 smells,0 nitpicks. One final paired compile gives CHECK/strict CLIPPY/LIB0 with zero diagnostics, core53/lower1447 catalogue and all51 exact controls PASS,0 failures,0 ignored. Prior49 actually reran. EmptyRaw50 and StartedRaw51 preserve actual original raw child/source, empty modeled cache/current Text, reset Seed and genuine queryNone/Complete two-member siblings with unavailable final parent. This denies unsupported own credit rather than admitting Raw. Current T4515/D7f321/CC0ba46, final5567/220/14 guard exact. Saved lower226 SHA256 8bac93e118976e8786af301dd5c1cec07f5e742795adee7de51b4c108cd422c9. Intermediate one-case image was never applied or compiled. No original-story RED, general namespace/Raw/Pict/primitive/canonical/typed/child/Q675/provider/funding/F353generic/F362LOCAL/Native/formal/final completion is inferred. No formal status change.

## Q-S961-INT-792, record the F357 QName provider dependency for F355

Normal provider-edge reconciliation identifies the omitted formal edge at .claude/plans/F-X355-design.md:6 and the F355 HLD14 dependency field. Existing F357 governing contract at .claude/plans/F-X357-design.md:1395 and:1522 makes F357 the sole QName export owner, while F355 plan339 and progress202 require its genuine completed integrated provider before API use. F355 consumes F357. There is no reverse dependency. Evidence .claude/scratch/F-X357-provider-edge-reconciliation-20261124, manifest fb4c1e9321b4e84dcaac235a538c3fdd2885c88da6627a9409c518ec8abe92dd.

INT adopts adding F-X357 beside F-X342 in only those two formal F355 dependency fields, preserving the existing F357-to-F342 edge. Keep F355 draft and all independent B1/B2 source, upper/reused/related/fallback/COW/funding/error/LOCAL duties. Q599's narrower existing-validator input route does not prove every QName consumer disappeared. No new provider story, export, private-prototype completion or API availability is selected. F357's already assessed contract may reach design approval independently of its draft F355 consumer. Implementation still requires the remaining global design barrier, fresh Base/source and actual completed providers. Register this process correction under S96.1. NextQ793.

F-X357 formal design approval recorded on2026-11-24. Exact prior soleplan c4522ba1 is the independently assessed current full-family contract. Root consumed the governing mechanism, retained criteria and ended full-family/correction/reconciliation reports. F342 is the completed provider. F357 owns the Core QName export and F355 depends on its genuine completion under Q792. Only design metadata changes. All165/nested/reader/API/error/Source/local/mutant/HLD and final requirements remain, with source feasibility and implementation unperformed. F357 is approved and unclaimed. The remaining12 draft plans still bar product implementation. No integration or completion total changes. Post-status policy and metadata checks follow.

Required post-F357-approval policy completed on2026-11-24:256 tests in55.894s,2 skipped,7 environment errors,0 assertion failures, exit1. Actual process-inspection permission and network DNS restrictions keep the required gate unpassed. Logs/classification are retained in .claude/scratch/S96.1-restart-20261116-1/F357-DESIGN-APPROVAL-20261124. No broader process access, skipped acceptance or product repair is selected. This does not create a green policy result, provider completion or claim authority.

F357 approval and Q792 dependency metadata are independently assessed with0 defects,0 smells,0 nitpicks. Root fully read .claude/reviews/F-X357-design-approval-and-q792-metadata-pass-1.md SHA256 8646ce343d619070b6a074edd650133fb8871f688917562d5138efec8d2de9b1 and adopts only that bounded consistency result. F357 is design-approved and unclaimed. F355 remains draft and depends on F342/F357, with genuine completed integrated F357 required before QName API use. All substantive A/field/nested/reader/API/error/Source/local/final requirements remain. Required policy is unpassed: actual exit1/256 tests/7 environment errors/2 skips/0 assertion failures. No broader access, waived gate, implementation, LOCAL, integration or global draft clearance follows. Formal112 states are42 completed,28 reviewed,21 approved,12 draft,6 pending,2 running,1 blocked, with70 integrations. NextQ793.

## Q-S961-INT-793, identify both relied-on Q731 source extents

Independent F358 old-error reachability contract pass1 reports0 defects,0 smells and1 nitpick. N1 cites .claude/scratch/F-X358-q731-old-error-reachability-20261124/ANALYSIS.md:17,34,40. Its declared source account omits the relied-on merge-root T1287-1529 and original late-test beforeimage D16714-16741. Root supplied both exact inputs during review. Report .claude/reviews/F-X358-q731-old-error-reachability-contract-pass-1.md SHA256 a5f2933c9eff77f7b1a59d27d6aab5c3f2a04f8ad89d87f2ba2c906706987df6.

INT adopts a separate immutable documentary correction identifying both direct inputs, actual used extents and hashes, and distinguishing the original test from the revised early discriminator. Correct the exhaustive-account statement through that successor note. Preserve the original sealed packet and ended nonzero report. No source, fixture, error order or runtime change is selected. Require a different affected contract pass until0 defects,0 smells and0 nitpicks before adoption. Original all-frontier old-error coverage and whole F358 B1-B4/provider/funding/formal/final gates remain open. Register this traceability finding under existing S96.1 F-X358. Formal story status stays draft. NextQ794.

## Q-S961-INT-794, cite the actual model-source call

Independent F355 immutable serializer completion contract pass1 reports0 defects,0 smells and1 nitpick. N1 cites .claude/scratch/F-X355-immutable-serializer-completion-design-20261124/PROPOSAL.md:27. The second source-only operation starts at canonical document.rs11736, while11732 is its preceding model_lineage_valid predicate. The first call11718 is correct. Report .claude/reviews/F-X355-immutable-serializer-completion-contract-pass-1.md SHA256 d4c2138f3c1101169426c19d141bf3db076c6f7a3822c7577f770795615fe36d.

INT adopts correcting only that second call anchor to11736 in a separately retained documentary successor. Preserve the sealed original and ended nonzero report. No transport semantics, source, fixture or runtime change is selected. Obtain a different affected pass until0 defects,0 smells and0 nitpicks before adopting this conditional component. Genuine row/envelope producer, installer, outer callers, required-proof fallback, B1/B2/provider/funding/formal/final gates remain open. Register the citation finding under existing S96.1 F-X355. Formal story status stays draft. NextQ795.

## INT adoption of corrected immutable serializer completion transport

Root fully read both ended independent contract reports, all8 original design members, the complete corrected proposal and exact4-member Q794 correction. All20 direct input pins authenticate, including both manifests and18 finite ordinary inputs. Pass2 reports0 defects,0 smells and0 nitpicks, SHA256016d48469474b6b39a9dac97f633650e086d6bc4e96754db14c821c051e785e5. Q794 resolves only the second call anchor11736. The original sealed packet and nonzero pass1 remain unchanged.

INT adopts the conditional five-method transport, actual final returned Arc association, attempt-local rollback and same sticky carry with existing validation/guard/copy/error chronology. The exact unchanged callable and caller matrices remain pinned under .claude/scratch/F-X355-immutable-serializer-completion-design-20261124. The corrected full proposal is .claude/scratch/F-X355-q794-completion-citation-correction-20261124/PROPOSAL-corrected.md SHA2563185daa555ea1ef3bf46d21c7e8e05c9d6d9761970396ea5dd66c1ecf1e4782b. Genuine row producer/envelope join, installer,11 outer callers and required-proof reuse/fallback semantics remain unselected. This is component design adoption only. No source/runtime/funding/B1/B2/provider/LOCAL/formal/final credit follows. F355 stays draft. NextQ795.

## INT adoption of corrected Q731 finite reachability analysis

Root fully read the5-member old-error reachability analysis and both ended independent reports, authenticated its12 direct documentary pins,3 source images and29 declared extents. Q793 correction4 and its5 prior pins plus exact original/current and numbered/decoded extent equations are authenticated. Affected pass2 reports0 defects,0 smells,0 nitpicks, SHA2560c2edd5542023025a36cda951c727e01b5b45aaa274364cffb6898f5de98cfad. The separate successor source account supplies the two omitted extents. Original packet and nonzero pass1 remain unchanged.

INT adopts only the source-backed finite separation: the original foreign-prefix predicate is prehelper, actual Field content makes the selected paired helper unsupported, and an actually empty publication Field set supplies no positive copied-Field demand. Full old-Result-first source order is retained. These facts exclude those two witness families, not every later admission or close error. Original all-frontier helper/write/admission/close/old-Err and actual delivered completion remain required OPEN. No coverage waiver, source/fixture/runtime change, dynamic precedence, B1-B4/provider/funding/formal/final credit follows. Other namespace-inserted admission analysis is separate and unadopted. F358 stays draft. NextQ795.

## INT adoption of bounded read-backed row association

Root fully read the complete upper row/envelope proposal, callable matrix, source index, acknowledgment and ended independent report. All34 packet members,6 source identities,2 direct documentary pins and29 numbered excerpt equations authenticate. Independent pass1 reports0 defects,0 smells and0 nitpicks, report SHA2569f796a76f514ba434664eb583ce6fb5d276af5fd484f435898888d0d0827fb40. Evidence .claude/scratch/F-X355-upper-row-envelope-join-design-20261124 manifestf48e2282489bbe815dc349112d320896582c38d3e843c6f80ffd77159cc302dc.

INT adopts only the read-backed request/envelope association direction: use the existing seven-input grouped lower writer with every genuine row and empty conservative declaration plans, retain actual borrowed request/output envelopes, transport them through actual copy and root-only insertion producers, then join actual same-buffer replay-selected paragraph spans. Origin still comes from the authenticated successful read/current group. Range, pointer, model or byte equality cannot create it. Extra full replay materialization, final producer location, final splice and payment are PROPOSED and unselected. Mixed non-paragraph and multiple-owner requirements, ordinary multi-row APIs, actual receiver/literal-error ownership,11 outer callers, COW/provider/B1/B2/formal/final duties remain required OPEN. No unsupported regression, source/runtime or whole-feature approval follows. F355 stays draft. NextQ795.

## INT adoption of valid canonical Text and Ruby subset analysis

Root fully read the finite namespace re-admission analysis and independent report. All5 analysis members,4 direct prior pins,2 source images and16 declared source extents authenticate. Independent pass1 reports0 defects,0 smells and0 nitpicks, report SHA256537cc50de18f503ffeed867f1ca8f6fc8de12f904d09783c9e661c867686e19e. Packet .claude/scratch/F-X358-q731-namespace-readmission-analysis-20261124 manifestcbb7d06973b1a878de8fc6b00214f13d326c129d58188264e05c482210f8ce02.

INT adopts the bounded preservation result for the existing valid canonical Word Text/simple-Ruby family only. It does not establish every retained XML domain, a new runtime result or the original all-frontier old-error witness. Original required coverage and B1-B4/provider/funding/formal/final duties remain OPEN. No source, fixture, status or acceptance change is selected. F358 stays draft. NextQ795.

## Q-S961-INT-795, cite actual drawing model replacements

Independent F355 outer caller ownership pass1 reports0 defects,0 smells and1 nitpick. N1 cites .claude/scratch/F-X355-outer-caller-ownership-design-20261124/CALLER-MATRIX.json:23. Singleton anchors29170 and29186 identify neighboring statements rather than self.document assignments. Report .claude/reviews/F-X355-outer-caller-ownership-contract-pass-1.md SHA256f26756b2d50d1c57d4ce5d18ba629eaf8d5c8395d0e6e6a50991f924bee8e4bc.

INT adopts a separate immutable matrix correction listing actual replacement ranges29149-29153,29171,29183-29184 and29220-29224. Preserve original26-member packet and ended nonzero report. No ownership, private signature, source, fixture or runtime change is selected. Require different affected pass until0 defects,0 smells and0 nitpicks before component adoption. Larger receivers/transitive callers/initializers and all whole-feature duties remain open. Register under existing S96.1 F-X355, which stays draft. NextQ796.

## INT adoption of corrected eleven-caller ownership classification

Root fully read the complete26-member caller proposal, all11 matrix rows, eight proposed private signatures, read account and both ended independent reports. All26 members and21 exact numbered excerpt equations authenticate. Separate Q795 correction4 authenticates with literal forward and inverse recovery. Affected pass2 reports0 defects,0 smells and0 nitpicks, SHA256c73a67ca722ecd6b6b9d32c7fc79307fa22f946dae1794aee227368a63329388. Original sealed packet and nonzero pass1 remain unchanged.

INT adopts finite classification of the11 known literal outer calls and conditional same-owner forwarding through the8 named existing private methods. Use .claude/scratch/F-X355-q795-caller-citation-correction-20261124/CALLER-MATRIX-corrected.json for actual replacement citations. Drawing model replacement retires old-current completion, callback/note projections cannot install, mutable flush retains its later work and three existing tests need whole-operation ownership. Earlier unclassified-row statements are superseded only for this finite census. Transitive callers, concrete larger receiver, actual initialization and real group installation remain OPEN. No source/runtime/API availability, provider completion or whole B1/B2/formal/final credit follows. F355 stays draft. NextQ796.

## INT adoption of enclosing-table and paragraph namespace mechanism

Root fully read the complete mixed-owner proposal, mechanism, source index, read account and ended independent report. All28 members,4 ordinary source identities and23 numbered excerpt equations authenticate. Independent pass1 reports0 defects,0 smells and0 nitpicks, SHA2566fd0bf88433654e41f14679cb1f03bb5510f75f4eb103a154e3a13d5dc6564b4. Evidence .claude/scratch/F-X355-mixed-owner-namespace-design-20261124 manifestd746b57c4b6423fbf60594dbc6751994e919c63565f35162bf00f3136d00565e.

INT adopts the conditional actual enclosing-table-root mechanism: complete certified TableCell/TableControlParagraph delivery emits paragraph declarations in the same whole table, then the existing Source-root closer applies only the actual selected tbl declarations. Preserve actual old replay conflict checks and same-table/header/frame proof because the closer skips existing prefixes by name. Drop pre-close paragraph output ranges, and create completion only for the actual post-close final block. No public API/key-count delta. BTreeMap declaration ordering is disclosed, not accepted as byte-identical output evidence. Genuine selecting fixture, inner owners/multiple owners, larger receiver and whole-feature/source/runtime/B1/B2/provider/formal/final duties remain OPEN. No stopped work is resumed or decided. F355 stays draft. NextQ796.

## Q-S961-INT-796, distinguish lexical matches from Paragraph constructors

Independent Paragraph borrow adaptation pass1 reports0 defects,0 smells and1 nitpick. N1 cites PROPOSAL.md:88, STATIC-PROOF.json:12 and CONSTRUCTOR-LITERAL-INVENTORY.json:300,307,314 in .claude/scratch/F-X355-paragraph-borrow-adaptation-design-20261124. Three ordinary format-string hits at canonical document.rs75290,75911,102032 are not Paragraph struct constructors. The finite census is55 lexical matches comprising52 constructors and3 string hits, with17 Document constructors rather than20. Report .claude/reviews/F-X355-paragraph-borrow-adaptation-contract-pass-1.md SHA256b50625304dd7c28c3566c748ea4a29e69f4f4aa076593c732614f4fc3f813633.

INT adopts a separate immutable documentary successor correcting counts and classifying those3 rows while preserving all55 exact lexical records. Original53-member packet and ended nonzero review remain unchanged. No source, signature, retirement, fixture or runtime change is selected. Require different affected pass until0 defects,0 smells and0 nitpicks before component adoption. Drop/NLL borrowing compatibility, compiler/consumer/SemVer consequences and all whole-feature duties remain explicit OPEN gates. Register under existing S96.1 F-X355, which stays draft. NextQ797.

## INT adoption of corrected ordinary Paragraph borrow protocol

Root fully read the complete borrow proposal, source index, direct-access map, static proof, read account and both ended independent reports. All53 original members,9 canonical Rust identities,45 exact numbered exports,170 method body hashes and55 lexical source-line equations authenticate. Q796 correction10 preserves all55 lexical records and correctly classifies52 actual constructors plus3 strings. Independent affected pass2 reports0 defects,0 smells and0 nitpicks, SHA2561015b7099aad2b541ce7c8f6bd641435f2f2d14be265a3d95cb9d4837ca92c03. Original packet and nonzero pass1 remain unchanged.

INT adopts the conditional root-slot storage/short-reborrow direction, retirement before COW and unsupported mutable exposure, alignment-only preserving leaf, and same-borrow take/call/restore only for source-proved unchanged delegated outcomes. Drop timing alone is not authority and never creates completion. Use the four corrected records under .claude/scratch/F-X355-q796-constructor-census-correction-20261124 with the unchanged method/source/direct-access inventories in the original53 packet. The finite170-method and52-constructor classification is not global typed/cfg closure.

The effective Drop/NLL Document-loan change, actual consumers and external borrowing compatibility, SemVer/F321 consequences, compiler/auto-trait/lifecycle qualification, authentic group construction/receiver and whole F355 remain required OPEN. Public method signatures being unchanged does not prove Rust source compatibility. A separate explicit compatibility decision is being designed. No source/runtime/installed API/provider/B1/B2/formal/final credit follows. F355 stays draft. No stopped work is resumed. NextQ797.

## Q-S961-INT-797, retain the actual class-output candidate receiver

Independent F355 transitive owner pass1 reports1 defect,0 smells and0 nitpicks. D1 cites PROPOSAL.md:62,74,76 and PROSPECTIVE-SIGNATURES.json:218-219 in .claude/scratch/F-X355-transitive-owner-design-20261124. The proposed shared class_bytes_in returns only bytes and drops its locally owned candidate before save_as_package_class performs its later old file output. Scalar transport and Weak tuples cannot retain that actual receiver. Report .claude/reviews/F-X355-transitive-owner-contract-pass-1.md SHA25641435b76944289f293b05a3157d0a8b6eb7a04af9c417125a2d0b259f3a7b695.

INT adopts returning the already owned output candidate alongside bytes from the single substantive private class-byte core. Retain that same candidate through each public root's final old byte/file work, then validate/accept or retire its actual tuples at the selected boundary. This changes the proposed private core return explicitly, with existing public signatures and one byte-production algorithm unchanged. Do not clone a comparison candidate, add a second writer or validate against a dropped owner. Preserve original73-member packet and ended nonzero report. Separate normal remediation and affected independent pass must reach0 defects,0 smells and0 nitpicks before adoption. Reopened-row binding and all broader source/caller/provider/formal/final gates remain OPEN. Register under existing S96.1 F-X355, which stays draft. NextQ798.

## INT adoption of explicit native Paragraph Drop compatibility decision

Root fully read the complete compatibility proposal, policy/consumer matrix, exact policy sections and ended independent report. All39 members,6 direct prior pins and32 exact finite source/policy export equations authenticate. At pre-adoption authentication15 whole inputs were exact, while the F355 whole-plan identity was historical read-time. Governing exports remain exact. This adoption appends to F321 too, so its earlier whole-plan pin becomes historical without changing those exports. Independent pass1 reports0 defects,0 smells and0 nitpicks, SHA25695a5050a80bb342b43447300bf79588c457f41218119b767ab6e7ef19165435d. Evidence .claude/scratch/F-X355-paragraph-drop-compatibility-design-20261124 manifest6e0a01c147582ffc442d9adc6dec90e4551b567278b6a8eed31f74520d62a7e5.

INT adopts retaining the substantive Q559/Q566 Drop and explicitly treating its effective native Rust borrowing change as a source-compatibility break. Unchanged method heads do not preserve old last-use/NLL behavior, including Borrowed variants and containers of Paragraph. Migrate actual named owners with lexical scope or owned-handle drop before parent reuse, after descendant loans end. Preserve existing edits/assertions, narrow handback and no-early-stamp behavior. Do not add a drop-only public finish wrapper or unsafe/model-clone escape.

Account for this F355 break alongside the existing F298/F301 breaks at F321's planned stable0.18.0 boundary. This does not demand a second minor bump beyond that same qualified boundary, choose an incubating version or authorize any version/tag/publication/push. Required old/candidate and migrated native compiler evidence, actual typed/cfg/auto-trait/MSRV/binding compatibility, all three native-host SemVer results and migration documentation remain UNRUN and mandatory. Path-based Python/WASM public handle APIs remain their existing contracts, with actual Rust binding compilation still required. The lower61 callable inventory is a different scope and cannot stand in for facade Drop compatibility. Whole F355, group constructor/receiver/source/runtime/provider/formal/final acceptance remain OPEN. NextQ798.

## INT adoption of additive inner-owner namespace API and full62 public recipe

Root fully read the complete API declaration, ownership/producer proposal, inventories, read account, full public positive use sequence, ninth-method recipe, static obligations and ended independent report. All35 API and10 consumer members authenticate, with5 ordinary source identities/28 exact numbered exports,10 direct pins and exact35+9 finite predecessor member seals. Retained53 and8 recipes/type names remain byte-exact. The62-key union has no duplicates and preserves every governing53 owner/name/id association and retained8 id association. Independent joint pass1 reports0 defects,0 smells and0 nitpicks, SHA256ae345f18b5e6c6f4ffc0a92c7302d7c1efdc124e2688dbc65c5747e255cb0ddd.

INT adopts the prospective additive contract: fourth opaque WordNamespacePublicationTarget with model/read loans, and ninth substantive source_model_body_item_from_read_with_namespace_declarations method. Existing8 signatures and returns stay unchanged. New actual Arc<ScopedWordSource> plus paragraph envelopes and explicit owner-kind/output envelopes avoid hidden getters and coverage-metadata identity. Final seventh payload carries that actual conservative Source owner and real borrowed plans. Weak liveness alone is not origin or active-attempt authority. Typed, retained and derived receipts must be issued by actual current emission/copy transformations, with actual frame/item/read/ancestor/producer validation. Generic namespace p receipts do not grant certified row authority.

The selected current design total is4 public types/9 lower methods/62 known method-accessor keys. This supersedes earlier3/8/61 descriptions only as a TOTAL, preserving their unchanged8 APIs and bounded historical evidence. The complete frozen full62 public-use recipe is selected with exact model/read/request/target/declaration lifetimes and legal repeat/finish consumption. No Rust client or compiler/runtime outcome is supplied. Actual final public-source inventory may differ and must reconcile by key/full signature.

HLD03/04/10/14 implementation updates, actual raw/derived constructor and caller union, Arc cache/active-attempt adaptation, ordinary/non-read counterpart, larger receiver/refusal/error chronology, full client qualification and three-host SemVer/F321 remain mandatory OPEN. New owner allocation/lifetime behavior is unqualified, with no stopped work resumed or decided. Canonical new API availability, source readiness, B1/B2/provider/formal/final acceptance are not claimed. F355 stays draft. No version/tag/publication/push is authorized. NextQ798.

## Q-S961-INT-798, correct newly tracked review prose

Register under S96.1 F-X383 delivery housekeeping. The local planning checkpoint made historical review records tracked. The required prose gate then found62 lines with77 prose semicolons. Independent punctuation-only pass1 cites every affected path and line. INT adopts its exact sentence-boundary and enumeration corrections. Original review preimages and before/after hashes are preserved in .claude/scratch/S96.1-q798-prose-repair-20261124. Historical digest references continue to identify those original preimages. No technical conclusion, runtime observation or product behavior changes. Required clean prose gate and independent correction assessment follow. NextQ799.

Q798 disposition: independent correction pass2 reports0 defects,0 smells and0 nitpicks. All45 preimage/current hash pairs,62 exact changed lines and77 punctuation substitutions authenticate. Root adopts the correction, with original source/runtime conclusions and historical digest identities preserved. Actual prose gate returns0,26 generated adapters remain synchronized and diff check passes. No product qualification or formal story completion is claimed.

## Q-S961-INT-799, distinguish textbox revision projection from saved owner text

Register this S96.1 finding under F-X383. Actual fixed-source owner regression reached the textbox case and observed two revision records with empty projected text, after six ordinary owner iterations passed. Worker test at comparison.rs:25746 imposed the same StoryRevision.text scalar assertion on every owner. Canonical revision.rs:1820-1862 returns empty text for an owner outside its admitted snapshot projection, and :1656 distinguishes independently modeled textbox stories from opaque outer traversal. No missing textbox revision or failed comparison has been established. The later complex donor cases were not reached and remain unqualified.

INT adopts a test-only correction to match A383-3. Keep exactly two actual textbox records, expected kinds and exact physical StoryId. Assert decoded deletion ampersand and insertion plus in the selected saved textbox revision wrappers, with both literal saved/reopened destinations, opaque sentinel and zero actual revisions after recompare. Package-wide substring presence is insufficient. Ordinary owner and complex body/header text expectations remain unchanged. No revision projection repair, new admission or product-scope expansion is authorized. Required affected execution and independent final microscope remain pending. NextQ800.

## Q-S961-INT-800 to Q-S961-INT-802, complete F383 implementation discriminators

Independent F383 microscope pass1 reports3 defects,0 smells and0 nitpicks in the frozen six-file implementation diff. Register each under S96.1 F-X383. Q800 is D1 at worker comparison.rs:25535,25574,25593,25607. Existing wrong ordinal, changed payload and duplicate-range controls do not supply an equal-text distinct physical owner or actual rebound namespace context. INT adopts independently issued owner/context publisher controls with qualified positive and unchanged destination on actual refusal. Q801 is D2 at worker test_python_docx_parity.py:1859-1867. The public installed recipe retains strings but no supported handle across comparison. INT adopts actual held/fresh post-success observations and current no-op/refusal retention controls, preserving both destinations and recompare assertions. Q802 is D3 at worker comparison.rs:25354-25379. Separate malformed and opaque cases plus a lexical/range joint fault do not distinguish checked parsing after shape. INT adopts a compound malformed-reference and opaque selected-leaf control requiring actual Error::Oxml before shape Error::Other, plus the reached compiled validation-order mutant.

These are missing promised test discriminators, not established production defects in the four-line Text/GeneralRef repair. Preserve existing cases and public contracts. Separate remediation in existing carriers, affected actual execution and independent pass2 must reach0 defects,0 smells and0 nitpicks. Report SHA256c81f23c40b13cec5c2e1fcdde905cc8dfc258a1fef1bef8962c445a3eec78e89. All consumer, mutant, scoped and final gates remain due. NextQ803.

Q799 final factual disposition: actual diagnostic records are both Body /word/document.xml owner_index0 fingerprint13830328908793027302, while the stronger assertion selected a TextBox identity. Current document.rs:42452-42484 documents containing-story fallback, and paired_story_owners at :20701-20755 establishes the pairing route. INT adopts the existing whole-drawing comparison witness. Require the actual fresh Body StoryId including fingerprint, two expected revision kinds, exactly one qualified textbox inside each real revision wrapper, literal original and edited textbox payloads with sentinel, no additional unowned textbox and both resolved/reopened single-textbox destinations followed by zero actual revisions on recompare. The original fixture has one physical textbox and the tracked replacement has two destination copies. No inner-textbox scalar revision claim, identity weakening or production-policy change follows. Required execution and independent affected review remain open.

## Q-S961-INT-803, correct the F375 HLD prose separator

Register under S96.1 F-X375. The worker's required prose gate found one prose semicolon in its existing HLD12 addition at docs/hld/12-testing-strategy.md:5082. INT adopts the punctuation-only full-stop correction. The worker preserved the failed gate, applied the exact own-section correction and obtained actual prose0 and generated-adapter drift0 with26 adapters synchronized. Product source, approved behavior and Native/installed observations are unchanged. Independent final working-diff review still covers that HLD addition. NextQ804.

## Q-S961-INT-804, count empty textbox owners in the F383 test observer

Register under S96.1 F-X383. After the independently clean pass2, the worker identified that its own qualified textbox counter at comparison.rs:25793-25815 handles paired Start/End but ignores Empty txbxContent. The no-extra-owner assertion at :25924 therefore misses an extra empty owner. INT adopts the smallest test-only correction: count the actual qualified Empty event using its measured source range and include a finite paired-plus-empty observation control proving both owners are counted. No product grammar, public behavior or revision policy changes. Existing positive fixtures contain nonempty boxes, so retain their actual consumer evidence with exact patch isolation. Required affected observer/owner execution and independent pass3 remain pending. NextQ805.

## Q-S961-INT-805, repair the F375 test-only Clippy loop

Register under S96.1 F-X375. After all eleven compiled semantic mutants were killed and the fixed source restored, required scoped Clippy exited101 on needless_range_loop at worker table.rs:4235. The span regression indexes widths through an existing bounded index range. INT adopts the equivalent enumerate iterator with take(count + 1) and skip(1), using the yielded width in the unchanged assertion. Preserve the same indices, assertion and count, with no product behavior change or lint suppression. Retain the failed log, require corrected Clippy and the focused fixed-source gate, and obtain independent affected review of assertion equivalence and retained mutation applicability. NextQ806.

## Q-S961-INT-806, repair empty-string comparisons in F375 integration assertions

Register under S96.1 F-X375. Corrected scoped Clippy next exposed two comparison_to_empty sites at worker integration_test.rs:53402 and :53637. INT adopts the exact test-only replacement of text == "" with text.is_empty() at both sites. Preserve the assertions, original failure log and precise forward/inverse proof. No product or behavior change follows. Require corrected Clippy, the fixed focused gate and affected independent review before preparation. NextQ807.

## Q-S961-INT-807 and Q-S961-INT-808, repair F383 test-only lint findings

Register both under S96.1 F-X383. Required scoped Clippy found Q807, reversed_empty_ranges at worker comparison.rs:25393, and Q808, useless_format at :25777. INT adopts the explicit Range { start: 9, end: 1 } representation for the same deliberate invalid scalar input, and the identical constant raw XML literal followed by to_owned. No input, assertion, product rule or public behavior changes. Preserve the failed Clippy log and exact forward/inverse patch. Corrected Clippy, the two affected cases and independent affected pass4 must pass. All six prior compiled semantic mutants retain their actual historical identities subject to precise equivalence proof. NextQ809.

## Q-S961-INT-809, separate F386 design approval from execution status

Register under S96.1 F-X386. Before claim, both shared F386 execution rows contained approved, while the canonical claim contract requires pending and reserves approval for the sole design plan and run state. INT adopts the exact two-row correction to pending, retaining the approved plan, approved run-state design and no owner. This normalizes execution metadata without revoking design approval or claiming implementation. Existing derived pending counts already include those approved rows and do not change. Require affected metadata checks before the ordinary clean-tree claim. NextQ810.

## Q-S961-INT-810, construct genuine F382 template branch fixtures

Register under S96.1 F-X382. TemplateEvaluation fields are private to template.rs at :1005-1025, while promised T-SOME/T-NONE cases need genuine Source and Bytes evaluation paths. Existing template.rs tests near :5475 construct real with_template_word_inputs, lineage and scoped program state. INT authorizes one substantive cfg(test) fixture constructor in that existing file to use those actual construction paths and invoke the existing repeated-block method for both branches, returning real results for the document aggregate assertions. No production API/visibility, module/file, fake owner/context or generic framework is introduced. The production prefix stays unchanged. This extends only the approved test-carrier scope, with branch witnesses, original errors, recorder equivalence and final independent microscope still required. NextQ811.

Q809 same-invariant closure: the remaining eight unclaimed execution rows F-X349, F-X357, F-X359, F-X388, F-X389, F-X390, F-X391 and F-X395 carried the same unsupported approved value in both shared execution tables. INT normalizes all sixteen cells to pending after confirming every sole plan and run-state design remains approved with no owner. No design approval, formal dependency, implementation state or derived pending count changes. Preserve exact beforeimages and row-diff receipt in S96.1-q809-execution-normalization-20261124. Independent affected metadata assessment and mandated status checks follow. No new finding ID is allocated for the same invariant.

## Q-S961-INT-811, close F382 late-guard test feasibility

Register under S96.1 F-X382. Bounded current-source inspection finds no Native-visible configuration seam for the lower checked output guard. General import constructs its candidate internally at document.rs:40776 onward, temporary comment serialization is internal at field.rs:6996 onward, and ID reservation precedes the entry clone at comments.rs:1222-1261. No cross-crate test hook, new API or oversized fixture is authorized. The original E-LATE checked-error, first-order and Native atomicity behavior remains required.

INT recommends assessing a composed proof using one actual existing small lower-unit checked-output failure on the same shared writer after entry namespace work, together with precise Native candidate/single-commit/unchanged-error propagation and actual public atomicity controls. Independent bounded source assessment must establish sufficiency before any validation-method amendment. Unrelated IO/callback evidence cannot silently substitute, and an insufficient route leaves E-LATE open. Ordinary remaining-case authoring continues, with no claim of final local acceptance or waived criterion. NextQ812.

## Q-S961-INT-812, qualify the actual F386 body element

Register under S96.1 F-X386. The first current-Base batch compiled but all twelve cases failed an observer premise before comparison: direct_word_element_spans_in_scope expects a supplied element root, while the test supplied only main_body_source's inner body range. INT adopts the test-only correction to derive the actual enclosing body bounds, close that physical element through existing source_child/context handling and inspect its actual paragraph children/spans. Preserve literal inputs, expected two paragraphs and raw/model assertions. No product change or synthetic source owner follows. Initial failures retain zero semantic RED credit. Corrected baseline2 actually admits twelve cases through comparison, pending save/reopen and resolution, with seven presence/shape semantic failures and five controls. Historical Source2 remains separately attributed. NextQ813.

## Q-S961-INT-813, use the current F386 attribute decoding API

Register under S96.1 F-X386. The first scoped all-targets check passed but emitted five unique deprecation findings, duplicated across lib/test builds, in new code at comparison.rs:13359 and revision.rs:2582,2644,2898,3147. INT adopts the repository's existing decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder()) form at those exact sites. Preserve qualified-name/state admission and original error ordering, with no lint suppression or unrelated payload rewrite. Original CHECK1 snapshots and ten emitted warning records remain retained. Corrected compilation, semantic GREEN and final scoped lint are still required. NextQ814.

## Q-S961-INT-814, preserve current rich bookmark allocation in F382 fixtures

Register under S96.1 F-X382. Two newly authored rich-row assertions used sequential imported body names, overlooking the existing post-import remap. mail_merge_sections_rich remaps records after the first at field.rs:5260-5292, while expand_rich_body remaps each region occurrence at :5511-5532 through :7642 and the bookmark-start allocator at :15233-15244. INT adopts only the literal body-name arrays MailMerge1/MailMerge3 for R-SECTIONS and MailMerge2/MailMerge4 for R-REGIONS. Preserve all relationship anchors, qualified ids, owner edges, copy counts and original failure logs. The prior two rows have no namespace RED credit until their intended predicate is reached. Required aggregate rerun and final independent test review remain due. No allocator or publication policy changes. NextQ815.

## Q-S961-INT-815 to Q-S961-INT-818, close F386 first implementation findings

Register all four under S96.1 F-X386. Q815 is the overbroad PriorAbsent Reject guard at worker revision.rs:3155, which treats ordinary supported current bold/italic bytes as retained opaque content and fails actual cases5/14. INT adopts existing protected_source_residual on the actual selected rPr with genuine inherited bindings, omitting only the exact selected direct change and ordinary top-level ASCII separator gaps. Preserve all other events, child payload, attributes, opaque/namespace obligations and old prior/descendant/render/retained errors. Require no protected residual in addition to the pure-prior, retained-output and root checks. Existing residual model-shared tables retain unknown attributes on modeled children that CT_RPr's typed projection can lose. No new parser/API/allowlist or whole-run/story read is selected. One bounded selected-fragment traversal and its actual work remain due to qualification.

Q816 is the literal pending '<w:i/>' observer at comparison.rs:25680, which rejects legitimate namespace-bearing Empty syntax. Require the actual direct qualified italic child and actual true modeled value, retaining prior bold/no italic and all opaque/root/literal destination assertions. Q817 is the case15 error predicate: require actual Error::Other and the specific self-closing run properties retain content message, with no any-error surrogate. Q818 is the two unused own-test imports reported at comparison.rs:25814 and :25886, removed without suppressions or assertion changes.

Independent classification assessment in F-X386-prior-absent-classification-contract-pass-1.md supports the selected existing source-residual route and its limits. Require positive other-supported-slot/alias/separator controls and negative unknown child attributes, nested extras, opaque events and retained revisions, preserving first errors and atomicity. Earlier19-case15PASS/4FAIL observations remain historical. Corrected source, actual GREEN, public consumers, mutants, scoped and independent implementation review remain required. NextQ819.

## Q-S961-INT-819 and Q-S961-INT-820, complete F382 namespace discriminators

Register both under S96.1 F-X382. Q819 is the missing exact local-declaration assertion: document.rs:59345 creates G-SHADOW xmlns:r=urn:foreign, while :59194/:59241 verify links without directly requiring that retained declaration. INT adopts the exact selected comment extra_attributes assertion, preserving all original criteria.

Q820 is the lower name-availability coverage gap. L-ALIAS at comments.rs:679 always binds preferred r foreign, so it does not prove the absent-preferred branch. Add one genuine alias-only/no-r subcase within the same row, with qualified input/output id and the generated local r declaration. L-EMISSION at :841/:880 occupies R/R1 but not promised Word W/W1 names. Add those real inherited declarations and exact qualified rdocxW2 start/end assertions, retaining R2 and every existing control. No named membership, input promise or production policy is removed. Preserve narrow forward/inverse deltas and require affected execution, meaningful sensitivity and independent final review. NextQ821.

## Q-S961-INT-821, constrain F386 pending checks to the actual edited owner

Register under S96.1 F-X386. The mixed opaque property test iterates every physical run's rPr in the whole document, including the deliberately untouched paired-empty sentinel, while requiring the edited owner's x:stamp. INT adopts a test-only constraint to all actual run-property owners within the first direct qualified body paragraph, selected by real XmlTree ancestry/bounds. Preserve del/ins descendants, require a nonzero owner count and retain all root/opaque/current/prior/true-italic/literal destination assertions plus the exact untouched sentinel. Add source span and ancestry diagnostics. A missing attribute on a genuine edited owner must still fail. The earlier19-of20 result remains historical and the sentinel explanation is not assumed until affected execution passes. No product behavior changes. NextQ822.

## Q-S961-INT-822, retain the F386 paired-publication diagnostic

Register under S96.1 F-X386. The Q821 affected mixed-case run reached a later nonempty-diagnostic assertion at comparison.rs:25639. Current paired_run_replacement at :24049 accepts the diagnostics vector but does not report the old unmodeled-property predicate, unlike compared_run_xml_impl at :20849. The approved Q183 contract retains this diagnostic across actual publishers.

INT adopts exactly one existing formatting_diagnostic at the successful non-delegated paired-return boundary, after both source publications and revision wrappers succeed, using the passed location and unmodeled_run_properties_differ predicate. Preserve ignore-formatting and existing ignored-field policy, early field delegation, projected/no-op behavior, original message and inter-run call order. Do not report per inserted publication or relax the assertion. Add mode/text-pair failure context. Required affected mixed/ignored execution and independent final source review remain due. NextQ823.

## Q-S961-INT-823 and Q-S961-INT-824, close F382 microscope coverage gaps

Register both under S96.1 F-X382. Independent full microscope pass1 bbd90ba68f8f240a48221527c2efa2e9f7089648f68dda756ba860196474762d reports two defects, zero smells and zero nitpicks. Q823 is the absent installed real late namespace publication refusal at test_core.py:25995. INT adopts the same small qualified Native late-host fixture through the installed public API, proving initial load and unchanged save first, precise late exception, unchanged package/model/comments/source and usable held Python handles. Preserve all four same-input nodes and current success, empty and TypeError controls. No callback or IO substitute.

Q824 is absent actual publisher coverage at lower comments.rs:621, :862 and :891 against A382-6. INT adopts finite subcases through existing standalone, body, table, header, footer and note publisher interfaces, or an exact source-backed mapping to existing tests that truly cover a context. Use actual enclosing declarations, qualified hyperlink, preferred/fallback collision and following sibling scope sentinel, checking expanded paired names and relationship id. Preserve the ten named memberships and current controls. No new carrier, public API or production change is authorized by this test finding. The ended review releases the source freeze for the sole F382 writer. Require affected execution, scoped verification and an independent successor review before preparation. Earlier first-source 24 Native and ten lower passes remain attributed to their actual producer, with later discriminators still pending. NextQ825.

## Q-S961-INT-825, distinguish unmatched F386 insertion provenance

Register under S96.1 F-X386. The diagnostic-only mixed run actually places urn:right and edited y root/opaque state inside Character inserted owners for alpha beta to alpha gamma, rather than only in content context. Independent unmatched-insertion-shell contract pass1 confirms the approved publisher table at plan:171/:173, None policy at :119 and separate paired Some policy at :177. Existing genuinely unmatched Insert with policy_shell None owns its edited source shell. This does not permit edited opaque state on paired or correlated cloned owners.

INT adopts owner-specific literal test expectations after retaining actual unmatched publisher/source correlation for those observed owners. Remove the overstrong package-wide URI ban, not the mandatory original-provenance assertions. No blanket ins exemption or fabricated original correlation. Every actual equal, paired and correlated cloned owner retains original x root/opaque/bindings, edited supported italic and original prior bold, with both paired-publication and granular-clone positive witnesses. Preserve diagnostics, untouched sentinel, source state, pending and both resolved/reopened literal destinations. Genuinely unmatched inserted state follows the existing own edited shell policy and must have its own explicit expectations. Actual source-backed observation and affected runtime remain required, with independent final review. No product namespace or correlation policy changes follow this test finding. NextQ826.

## Q-S961-INT-826, repair review prose punctuation

Register under S96.1 F-X386. The tracked-only prose gate finds one prose semicolon in F-X386-unmatched-insertion-shell-contract-pass-1.md:7 after the new report is tracked. INT adopts the single sentence-boundary substitution and retains the exact original bytes and before/after identities in canonical scratch F-X386-review-prose-q826-20261124. No finding, contract, product or runtime evidence changes. The earlier pre-tracking prose result did not include that new report. Rerun the tracked prose gate. NextQ827.

## Q-S961-INT-827, correct the F386 literal test payload access

Register under S96.1 F-X386. Q825 combined CHECK stopped with a type error at comparison.rs:25943 before test build or body execution: RunContent::Text holds CT_Text, so the actual string is value.text.as_str(), not value.as_str(). INT adopts only that existing-field access correction in the new literal fragment observer. Preserve all literal expectations and ownership predicates, original CHECK101/source/diagnostics and no semantic execution credit. No production change. Batch corrected cases with other ready required controls at the next compiler lease. NextQ828.

## Q-S961-INT-828, preserve actual direct numbering selection grammar

Register under S96.1 F-X386. Independent F-X386-q184-numbering-selection-contract-pass-1.md establishes one contract defect, zero smells and zero nitpicks. The unshipped Q184/C11 claim that direct numPr/del is selected is inconsistent with current and Base grammar. revision.rs:3918 admits only ins under numPr, :3765 constructs metadata only for modeled elements, and selected_owner_markers at :3507/:3529 requires that metadata.

INT adopts the precise active-plan correction and an actually admitted coherent opaque numPr/del control with distinguishing payload. Both resolution directions must select zero and preserve immediate bytes/model/held state, without eager owned-state validation. Preserve existing modeled ins/Reject empty/nonempty return checks and old first-error priority, plus actual valid deletion consumers in supported paragraph, hyperlink, control, run-property and row-property contexts. No product grammar, qualification or selection expansion. The full pre-amendment plan is retained in canonical scratch F-X386-q828-plan-before-20261124.md. Earlier Q184 historical design descriptions remain attributed and are superseded only for this incorrect direct deletion callability claim. Actual added control, remaining strict grammar cases and independent final implementation review are required. NextQ829.

## Q-S961-INT-829, qualify public-compatible F382 fixture companions

Register under S96.1 F-X382. Fresh wheel build passed, but all four installed nodes on each Python3.9/3.12 failed during constructor setup before insertion. Native fixtures deliberately use internal comment hyperlink targets, while Python eagerly observes story owners and requires External hyperlink edges. Independent public-fixture-qualification contract pass1 confirms the mismatch and the existing General external-edge path. These eight failures remain qualification failures, not namespace RED or successful late refusal.

INT adopts five ADDITIVE separately frozen Native-qualified public-compatible companions: four same full111 namespace topologies and one late host, with actual owner-local hyperlink edges using fixed literal external URLs. Preserve every original internal Native input, hash, target payload-part graph, all24 rows and rich external-refusal policy. Export distinct companion names without overwriting internal files. Change only the mode/target required for public admission and the inapplicable external payload-part read in companion assertions. Exact qualified id, actual comments owner, edge multiplicity/type/External/literal URL, raw/model equality, labels, anchors, namespace/opaque state, temporary import progress, source preservation and saved/reopened graph remain mandatory.

Native must actually qualify the companion donor load and General import, and the companion late host's clean load/save/full graph followed by precise late InvalidValue after candidate entry/temp progress and complete atomicity, before Python consumes those exact bytes. Keep four installed node identities and all Q823 held-handle/revision/comment/source/late XmlError assertions on both interpreters. No loader guard weakening, API, import flag, rich policy, baseline, historical input or acceptance waiver. Update the approved HLD12 local test description to distinguish preserved internal Native graphs from external public-compatible companion edges. The full prior plan is retained in canonical scratch F-X382-q829-plan-before-20261124.md. Unchanged product/binding bytes may retain the actual fresh wheel after exact applicability authentication. Test-only companion construction/export still requires actual affected Native and installed execution plus independent review. NextQ830.

## Q-S961-INT-830, simplify the existing test recorder type

Register under S96.1 F-X382. Strict all-target/all-feature Clippy reports type_complexity at field.rs:6 for the existing cfg(test) thread-local RefCell<Option<Vec<(Vec<u8>, Vec<u8>)>>> recorder, with two macro-expansion emissions from that one site. INT adopts one concrete test-only alias for the real before/after byte-buffer pair, retaining the same Vec storage, producer and consumers. No new generic, wrapper, API, module, lint suppression or production behavior. Preserve failed Clippy101 and exact repair/inverse evidence. Nine actual semantic mutant kills and exact source restorations remain attributed. Preparation waits for affected independent review, corrected scoped lint and applicable focused checks. NextQ831.

## Q-S961-INT-831, independently reopen the numbering test input

Register under S96.1 F-X386. The new23-body CHECK stops101 before build or bodies at comparison.rs:26753, where the opaque numbering test calls nonexistent Document.clone(). INT inspected the fixture: it is already reopened from the modified package and remains unedited before its per-direction loop. Adopt independently reopening that same actual document.package.clone() with existing Document::from_package for each direction. Preserve admission expectations, exact input bytes, zero-selected assertions and package/model preservation. No product, grammar, source substitution or semantic RED credit. Retain original failed CHECK and tiny forward/inverse evidence. Keep the current full microscope freeze unchanged until that review ends, then enter a distinct remediation phase and obtain affected execution/review. NextQ832.

## Q-S961-INT-832 to Q-S961-INT-834, close F386 full microscope coverage gaps

Register three findings under S96.1 F-X386. Independent full microscope pass1 ends with four defects, zero smells and zero nitpicks. D1 is existing Q831, not a new ID. The ended review releases the full source freeze for a separate normal remediation phase.

Q832/D2 cites test_python_docx_parity.py:1918/:2004 and CLI integration.rs:10569/:10736. Current successful public matrices use simple presence/formatting forms, while opaque public cases only refuse. INT adopts compatible both-present bold/X to italic/Y positives in BOTH existing public carriers, with qualified pending current/prior original root/opaque/bindings and edited supported slots, existing diagnostic, input/held/sentinel checks, pending and both resolved save/reopen and repeat actual zero revisions against literal projected destinations. Preserve the authorized unmatched Insert distinction where applicable. Native success or public refusal cannot discharge these A4/A11 positives.

Q833/D3 cites comparison.rs:26396/:26422. The purported nonempty numbering control fails the old prior error before new validation. INT adopts a genuinely admitted nonempty retained sibling that renders successfully before selected owned numPr/ins provenance refuses, plus plain/foreign or unknown-version positives for successful empty and nonempty returns with exact remainder/counts. Preserve the old-error control, exact new error and complete unchanged state, opaque numPr/del zero-selection and unchanged grammar. This must discriminate skipping validation only on the nonempty path.

Q834/D4 cites comparison.rs:22450. INT adopts an actual generated-state preferred rdocxPr/mc collision control with genuinely USED inherited and child-local opaque QName/MC obligations. Require fresh correctly expanded state and MC names without changing prior bindings, exact opaque preservation, pending save/reopen and both resolved destinations, beside an ordinary positive. Imported lookalike negatives cannot discharge the producer branch. No new parser or product algorithm change is authorized solely by this test finding.

Batch Q831 and these coverage repairs in existing carriers, preserve full before/after and prior qualified outcomes, then require affected compilation/execution, independent successor review, meaningful mutants and scoped gates. Any actual product contradiction needs precise same-owner adjudication. Word retention of all three values and every final gate remain open. NextQ835.

## Q-S961-INT-835, preserve exclusive attribute branches in the collision test

Register under S96.1 F-X386. Freeze2 CHECK stops101 before test build/bodies at comparison.rs:26954: the decoded String value is moved into the owned-state result at :26951 and then potentially reused by an independent MC condition. INT inspected both predicates. Their fixed expanded namespace URIs are distinct, so the second branch is mutually exclusive with the first. Adopt only else-if control flow for that second test-only branch, with both predicates, decoded values and assertions unchanged. No clone, product change or semantic RED credit. Retain original failed CHECK and exact forward/inverse repair evidence. Full affected pass2 has ended with zero source findings on Q831-Q834, allowing this distinct remediation phase. Corrected Native25, CLI mixed execution and tiny independent affected review remain due. The separately executed new mixed Python three-mode cases passed on both interpreters under exact unchanged-wheel applicability. NextQ836.

## Q-S961-INT-836, observe current model bytes in the prefix collision test

Register under S96.1 F-X386. Corrected CHECK/build pass and Native25 reaches24 passing bodies. Only Q834 fails at comparison.rs:26926 because its initial in-memory observation reads the old cached package after compare, before finding rPrChange. Compare updates the model and to_bytes serializes a candidate rather than replacing self.package. The failure is a stale test observation, not proof of missing generated state.

INT inspected both Q834 raw XML reads and existing Document::main_part_with_body_spans at document.rs:31674, which calls serialized_main_part for actual current-model bytes. Adopt that existing provider for the inspect_opaque closure and generated-state loop only. Retain every generated state/MC/QName/opaque assertion, actual pending/from_bytes/reopened model observation and both literal resolved destinations. No global helper, product publication or package-update behavior changes. Preserve the failed body and all24 passing bodies. Run only the corrected affected case after CHECK, with a tiny independent affected review. The new mixed CLI three-mode body and installed Python three-mode rows on both interpreters already passed separately. NextQ837.

## Q-S961-INT-837, expose the collision test's actual namespace context

Register under S96.1 F-X386. Q836 CHECK/build pass and the corrected Q834 reaches a later root_scope predicate at comparison.rs:26892 expecting mc to retain urn:occupied-mc. Earlier opaque/current-text observations pass, but the failing message does not show actual current XML or bindings. No fixture, namespace-policy or product conclusion follows that predicate alone.

INT adopts diagnostic-only actual XML and root_scope context on that unchanged assertion. Preserve predicates, source, prior failed receipts and all qualified results. After the active F376 compiler boundary, execute only this affected observation, then assess actual used opaque scopes and MC obligations before any assertion or product change. Do not narrow to local-name checks, assume declaration relocation or treat this as a demonstrated producer defect without bytes. The concrete message-only forward/inverse is frozen separately. NextQ838.

## Q-S961-INT-838, qualify merge fixtures against one real input history

Register under S96.1 F-X376. First tests-only Base CHECK passes and three actual tests expose genuine admitted semantic-origin/mixed, non-origin/all-empty, section/opaque and both absent-direct numbered-default losses. Ordinary controls pass. Five semantic-origin/all-empty survivors fail only full equality after reparse because isolated issue432 paragraph fixtures carry w/m cached bindings while the real document has w/r/mc/wp context. Those cache-only failures are unqualified, not additional semantic RED.

INT inspected f376_merge_pair at table.rs:5122-5182 and expected-content construction at :5206-5215. Adopt one actual whole-document save/reopen BEFORE merge, capture both complete CT_P inputs from that admitted normalized document and derive expected full content from those exact inputs at all three helper callers. Retain full property/raw equality, actual output/reopen equality, topology, ordinary positives and effective numId7/level0/real graph premises. Do not reduce to text or selected fields, fabricate context or alter production. Preserve the initial raw logs and exact classification, then qualify the corrected three-test Base batch before product repair. NextQ839.

## Q-S961-INT-839, qualify the generated-state collision publisher

Register under S96.1 F-X386, retaining Q834/D4 as open until actual qualification. Independent generated-collision-fixture contract pass1 confirms the Q837 bytes contain whole-run del/ins and no rPrChange. Opaque direct run siblings change modeled-boundary signatures and select paired replacement. Foreign mc is preserved locally, so guessed document-root declaration placement is not the required semantic predicate. This supplies no marker collision credit and establishes no product defect.

INT adopts the source-backed test-only replacement: retain equal text A, absent-to-bold properties, sentinel and two real documents. Put genuinely used inherited preferred-prefix collisions and QName/MC obligations on the first paragraph opening. Put genuinely used distinct child-local bindings and attributes on its supported w:t opening. Use identical openings/text on both sides and no opaque direct run siblings. Existing text/paragraph source preservation and ordinary comparison provide this carrier without new admission or product changes.

Require actual RunPropertyChange and qualified direct rPrChange with prior-absent BEFORE collision assertions, excluding whole-run del/ins as producer qualification. Check effective bindings and expanded names at each paragraph/text attribute, lexical QName/MC token and generated state/MC attribute, preserving the original foreign/child URIs and exact opaque values. Do not require a particular document-root declaration position. Preserve pending save/reopen, both literal destinations and their reopen/model/sentinel/repeat observations, ordinary positive controls and all failed fixture/diagnostic receipts. Execute the corrected case and obtain affected independent review before closing Q834. NextQ840.

## Q-S961-INT-840, remove the unused initial test binding mutability

Register under S96.1 F-X376. Q838 CHECK passes with one own-test unused_mut warning at table.rs:5132. After pre-merge normalization moved the actual merge into the second block, the first construction binding only edits through its existing inner mutable reference. INT adopts removing only that first binding mut, with all fixture, expected-content and numbering assertions unchanged. Preserve the warning log, count no warning as RED and keep production Base-exact until the qualified baseline boundary. The corrected batch has29 genuine admitted old losses and13 positive observations, with prior cache-only failures now passing. NextQ841.

## Q-S961-INT-841, distinguish physical source from normalized writer observations

Register under S96.1 F-X386. Independent text-attribute-preservation assessment pass1 explains that Q839 proves a current-writer observation failure, not yet physical preparation/publication loss. CT_Text models text and preserve_space only. Normalized main writer bytes can omit opaque text attributes while flush preserves an unchanged physical source. The earlier text-attribute control is inside retained raw VML textbox content and did not establish ordinary body-run support. The earlier stale-package diagnosis was not proven by the then-missing marker, whose fixture actually selected whole-run replacement.

INT adopts one bounded diagnostic pass on the unchanged genuine marker fixture. Capture initial package and clean current-writer bytes separately for both inputs, actual comparison_input prepared package bytes, post-compare installed package and current-writer bytes separately, and actual pending to_bytes/reopened package bytes. Retain exact openings, use-site meanings, hashes and lifecycle labels. Do not demand that an unmodeled raw attribute exist in CT_Text or infer that normalized output is authoritative physical source. Keep all final source-preservation assertions and no fixture substitution or product patch.

Only if prepared source retains an opening but installed output loses it may deeper actual typed-slot/tracked_xml observation be added. Otherwise select the correct physical output owner and keep model-state checks separate, or repair the actual earliest source owner if loss is proven. No new API, hook, parser, model field, resource experiment or admission change. The recorded current-writer failure and every earlier receipt remain immutable. Q834 remains open until genuine marker, source meanings and both destinations actually qualify. NextQ842.

## Q-S961-INT-842, format diagnostic digest bytes with the existing spelling

Register under S96.1 F-X386. Q841 diagnostic compilation stops101 before body execution because two SHA digest Array values do not implement the requested LowerHex formatting at comparison.rs:26911/:26942. No byte-owner observations ran. INT adopts the existing repository byte-iteration lowercase-hex spelling at both diagnostic-only sites, with identical digest inputs and meaning. No helper, dependency, predicate, fixture or product change, and no compiler long-type file read. Preserve the failed compilation and execute the same one affected diagnostic after the exact correction. NextQ843.

## Q-S961-INT-843, verify preservation at the proved physical output owner

Register under S96.1 F-X386. The actual Q842 diagnostic executes all ten owner observations. Both initial and prepared physical inputs retain the exact text opening. Post-compare installed and pending saved/reopened main bytes match SHA25682f93039d2a427c65eb8570e578105be416a5edb1a610fa461f6145c8e8c24c5 and retain it. Normalized current-writer output omits it already for both clean inputs. No physical preparation, publication or save loss is demonstrated.

INT adopts correcting only the two Q834 readers to the actual physical package main at the proven compare/resolution/reopened lifecycle points. Preserve the complete Q839 supported fixture, actual marker qualification, expanded scope/QName/MC/opaque values, current-model properties, both literal destinations and repeated observations. Remove temporary diagnostic machinery from the permanent case while retaining all exact diagnostic source/log/owner bytes in scratch. Do not require the normalized writer limitation as product behavior and do not change production. Affected microscope6 is zero defects, zero smells and zero nitpicks. Corrected CHECK/build/one-case execution passes, completing the current Native25 qualification as the unchanged prior24 plus corrected1. Mutants, scoped and final gates remain due. NextQ844.

## Q-S961-INT-844 and Q-S961-INT-845, close the first retention proof compile boundary

Register both under S96.1 F-X376. First retention implementation CHECK stops101 before tests with three diagnostics from two narrow causes. Q844 is ambiguous BytesText.as_ref receiver inference at table.rs:1223/:1270 in the new finite source proof. INT adopts direct deref-slice is_empty/iter calls with identical byte and whitespace predicates. Q845 is the nonexistent CT_TblPr.style field at :1397. Use its actual style_id field with the same selected table-style lookup semantics. No admission, public API, proof-policy or runtime-result claim changes. Preserve failed diagnostics and do not count compilation as GREEN or RED. Freeze exact corrections, then resume scoped qualification at the next compiler boundary. NextQ846.

## Q-S961-INT-848, distinguish source grammar from actual current projection

Register under S96.1 F-X376. Independent Started-property fixture contract pass1 confirms one unshipped contract/fixture discrepancy and no product defect. Started jc is retained in revision_xml with jc None, while Empty jc sets typed Right. The unchanged finite typed guard rejects that raw capsule. Expanded tests failed an equal-typed premise before merge, not a retention rule.

INT adopts the explicit active-plan amendment: Start/Empty source grammar acceptance and actual finite current typed eligibility are independent conjuncts. Keep Started jc on every layer as retention with its actual None/raw premise, and separately prove its source-only checker acceptance. Add genuine Empty and Start/End pPr-root default-projection positives per layer. Retain all Empty-jc clean/opaque-root/opaque-child equal-typed pairs, numbering, current edits, duplicates, aliases and A8/T9-T11/source identity obligations. No lower parser, existing finite helper, admission or merge policy widening. Preserve initial expanded failure/logs and qualify the corrected complete aggregate before provider readiness. The full pre-amendment plan is retained in canonical scratch. NextQ849.

## Q-S961-INT-846 and Q-S961-INT-847, qualify mutation sensitivity and preserve the one-byte splice

Register under S96.1 F-X386. Q846 retains the original15 campaign exactly:13 compiled semantic kills and two initial survivors with zero kill credit. Independent first-publication assessment proves only successful-output equivalence for exact M07 under the current branches, not universal Result/error equivalence. Keep that limit and the literal source-role contract, with no invented compound-error witness or successful-case sweep. M08 is requalified using four existing literal lifecycle cases: two actual semantic failures and two passes after successful compilation, exact restoration. A separate M16 first-publication ignored-source-guard variant is killed by the existing ignored-formatting case with an actual retained-children refusal. There are now15 distinct meaningfully killed variants, plus uncredited M07, not a claim that all initial15 were killed. No existing first-error criterion or final rider is waived.

Q847 is one strict Clippy byte_char_slices site at revision.rs:2684, emitted twice. INT adopts only [b'/'] to *b"/", both the identical one-byte array passed to the same splice. Affected microscope7 is zero findings and preserves prior semantic applicability without new binary credit. Corrected strict Clippy and three narrow self-closing/root controls actually pass on final restored source. Original lint, campaign, survivor and all follow-up packets remain distinct. Normal preparation still requires reconciliation of the complete local evidence and every named pending final gate. NextQ849.

## Q-S961-INT-849, qualify the installed header fixture namespace history

Register under S96.1 F-X376. Both installed interpreter runs reach ten passing direct/nested observations, then fail the immediate header/tracked-mark full paragraph XML equality. The observed added mc/r/wp declarations follow existing standalone fragment publication. Independent installed-header-fixture contract pass1 confirms one fixture qualification discrepancy and no demonstrated product defect. Original generated ZIP bytes were not exported, so preserve the actual construction source and failure XML without inventing input hashes or later observations.

INT adopts the test-only correction before the existing load/save/reload: preserve actual existing main-root mc/r/wp prefix bindings on the generated header opening, retaining existing header declarations and conflicts explicitly. Keep every complete paragraph XML, tracked mark, source/member, neighbor, same-cell, returned/held/fresh, save/reopen and atomic refusal assertion. Do not strip compared declarations, weaken equality or change production. Retain both original failed logs and test snapshot. Corrected installed execution on both interpreters remains required before full LOCAL qualification. NextQ850.

## Q-S961-INT-850 and Q-S961-INT-851, complete the required current-context discriminators

Register under S96.1 F-X376 from full independent microscope1, two required test-coverage defects and zero smells or nitpicks. Q850 adds an admitted absent-direct-property inherited positive numId with no instance. Qualify the selected layer, actual missing numbering definition and complete original paragraph/source before merge. Require full retention and save/reopen preservation. Keep real id7 graph and explicit cancellation cases unchanged. Direct unresolved properties do not discharge inherited context.

Q851 extends the existing selected-layer edit loop with actual current revision-bearing paragraph properties over unchanged independently clean retained source. Qualify the current revision and old clean capsule separately before merge, then require full paragraph/source retention and output/reopen equality. Keep ordinary left edits, current numbering and clearing cases intact. INT adopts these minimal existing-aggregate additions without production, parser, resolver, API or test-carrier changes. Full source review found no production logic defect. Compile and execute the affected complete context aggregate, then obtain an ended independent affected review. Installed qualification, controls, mutants, scoped and full genuine LOCAL gate remain due. NextQ852.

## Q-S961-INT-852, give the controlled empty header paragraph one lexical history

Register under S96.1 F-X376. Both Q849 installed runs reach twelve passing route observations, then fail full XML equality on a doubled versus single separator before namespace declarations in an empty paragraph opening. Independent empty-header-fixture contract pass1 traces the exact existing source closure and modeled publication spellings. No product loss of text, attributes, opaque payload or namespace meaning is established. Original fixture ZIP bytes were not exported and no such input hash is claimed.

INT adopts only the exact controlled generated header token replacement from `<w:p />` to `<w:p/>` after ElementTree serialization and before the first load. Validate that no-attribute empty-paragraph premise. Keep namespace preservation and all immediate/fresh/reopened full XML, source/member, graph, held-state and refusal assertions unchanged. No arbitrary XML normalization, output rewrite, comparator weakening, parser or product change is authorized. Preserve both failed runs and source epochs. Corrected installed execution on both interpreters remains due. Any remaining difference is a new finding, not permission to normalize output. NextQ853.

## Q-S961-INT-853, keep real producer channels outside the representation premise

Register under S96.1 F-X393 from independent producer-observer source pass1, one defect and zero smells or nitpicks before fixed runtime. Extending observation arrays to six channels left two existing R1 comparisons matching four-channel slices against entire six-channel arrays. INT adopts only slicing the two right-hand repeat_ok and equal_bytes operands to the original first four channels. Preserve every representation premise and zero criterion, all real C08/C12 channels, source/backing/caller-state assertions and actual Result ordering. No compile or runtime failure has occurred at this finding and no RED credit is awarded. Obtain ended affected source review before fixed runtime. Full R2-R6, meaningful mutants, scoped gates and full independent microscope remain due. NextQ854.

## Q-S961-INT-854, isolate the actual paired-root restoration ownership cases

Register under S96.1 F-X393. Current R2 preparation cannot honestly select all four storage combinations by changing program source flags or transplanting ranges. INT adopts factoring the existing substantive C04 algorithm into one private helper in template.rs, proposed restore_paired_copy_root(parent: &TemplateReplay, relative: Range<usize>, child: TemplateReplay, operation: &mut ScopedWordOperation) -> Result<TemplateReplay>. The real caller invokes it only after its existing child replay, with the actual immutable parent and checked relative range.

Move the existing two-branch algorithm without changing error or producer order. Reborrow the checked original alias, parse its opening at the existing point, keep actual scoped composition for two Scoped inputs, and preserve consuming finish validation plus the existing owned fallback for the other combinations. Preserve every bounds, namespace, operation-ownership, real-copy and Result obligation. No Source origin is fabricated, no hidden alias clone or Source-to-raw permission bypass is added, and no public API, file, generic or flag changes. The helper owns real branch behavior and reduces the large replay body's ownership cases. R2 tests use actual same-operation Source producers and genuine unscoped bytes, with the full public R4/R6 context checks still required. Freeze and independently assess the extraction and its discriminators before fixed runtime. This is a private implementation refinement, not acceptance or a waiver of final-reopen R5. NextQ855.

## Q-S961-INT-855, update the old merge expectation while preserving grid controls

Register under S96.1 F-X376. Actual unchanged issue432 controls pass5. The existing fx293 selection passes4 and fails its semantic/opaque test tail, which deliberately expected the old broader merge to erase a numId7-only paragraph. Its preceding span refusals and full candidate equality checks complete. INT inspected the literal numbered fixture, old comment and actual Total-newline versus Total failure. This is the intentional F376 merge retention delta, not a span policy regression.

Adopt only that tail's test expectation and comment: capture both complete actual pre-merge CellContent values, require the exact retained concatenated content and numId7 after merge, paragraph count2 and text Total followed by its paragraph separator. Preserve every span/refusal fixture, first-error and candidate equality assertion. No production, F293 finite helper, omission or admission change. Keep the failed control log and source epoch. Rerun the affected complete existing test, run the remaining control selections, and obtain ended independent affected review before qualification. Mutants and strict scoped gates remain due. NextQ856.

## Q-S961-INT-856, correct the committed review prose and gate result

Register under S96.1 F-X393. The staged first-fixed-tests-source assessment contains five prohibited prose semicolons on one line. Its prose check reported one affected line, but INT allowed a shell command chain to continue and created e7c31a30 with an incorrect passing prose trailer. That prose gate did not pass. No execution, product or provider credit follows the assessment.

INT adopts an exact punctuation-only correction by the original review author, retaining all findings and limitations, then an actual passing tracked prose check and a normal forward commit. Preserve the failed gate and original commit rather than rewriting history. Subsequent dependent gate and commit operations must stop immediately on any failure. No source, test assertion or acceptance criterion changes. NextQ857.

## Q-S961-INT-857, own the two cross-route test output snapshots

Register under S96.1 F-X393. First fixed scoped CHECK stops101 before library build, catalogue or bodies with two own-test E0597 sites. Package get_part returns a borrowed byte slice, so clone copies the borrow and cannot survive the reopened Document used by each output collection loop. INT inspected both sites and adopts to_vec only at those two test snapshot collection points. Preserve identical byte comparisons and all other predicates. These snapshots are outside production observation windows and grant no Source, copy credit or production optimization permission.

No product or observer-prefix change, helper API, hidden production copy or semantic RED credit is authorized. Keep the original compiler records and separate inline recorder warnings. Freeze the exact correction, obtain affected independent source assessment and qualify the same first fixed batch. Dependent build and body stages remain unvisited until actual successful compilation. NextQ858.

## Q-S961-INT-858, require the exact prospective final-reopen error

Register under S96.1 F-X393 from the independent prospective final-reopen source assessment, one test-coverage defect and zero smells or nitpicks. The unapplied Document test tail checks only an entry-count message substring. INT adopts matching the existing Native Error::Opc wrapper and PackageLimitExceeded entry-count kind with limit0, together with its normal message, while retaining actual hook consumption, callback completion, full caller atomicity and subsequent success assertions.

Use only the existing private final-reopen hook and its established error. No new hook, accessor, error class, limit, allowance or Source authority is authorized. Correct and freeze the scratch proposal for affected independent source assessment. The test remains unapplied until F376 is integrated and retired and INT explicitly releases the Document carrier. Earlier errors or a missed hook remain unqualified. No runtime or final-reopen credit exists yet. NextQ859.

## Q-S961-INT-859, Q-S961-INT-860 and Q-S961-INT-861, qualify the three first fixed fixtures

Register under S96.1 F-X393 after independent first-fixed fixture contract pass1, three test qualification defects and zero smells or nitpicks. Corrected fixed2 CHECK and library build pass with nine actual catalogue members. Six bodies pass and three fail at distinct boundaries, without a new product cause established.

Q859 adopts only the existing full Error::Other message with invalid-template prefix for the R2 negative bounds assertion, plus an actual-error diagnostic. Keep every positive storage combination and parent/bounds assertion. The first raw/raw positive passed, while the remaining three combinations were unvisited. Do not change the helper or error constructor.

Q860 retains copied-note root scope. Use a root row value deliberately distinct from the body iteration values, preserving the row note expression as a scope discriminator. Require two distinct referenced imported copies and the retained original normal note, with actual IDs, root-evaluated values and save/reopen graph matching current policy. Do not require deletion of the original or equality of references with every normal note. Keep the actual missing-path failure and do not add iteration-scoped note evaluation.

Q861 records that the old aliased row package loads, but first legacy render refuses existing original/prepared owner correspondence before replay. No particular differing field or missing-section cause was observed. Derive an admitted positive from an actually authored four-row table and complete current serialized history, then preserve that real structure while adding qualified aliases and exact opaque row/sentinel payload. Retain all three routes, escaped values, output order, callbacks, unrelated member and exact cross-route output comparisons. Keep the original failed fixture/refusal. No guard, parser, source policy or compared output normalization is authorized. A further refusal remains unqualified and requires its own actual evidence.

Freeze these test-only corrections for affected independent review and actual qualification. All previously open owner, overlap, real-copy/error, final-reopen, F331, HLD, mutant, scoped and full microscope obligations remain. No full LOCAL, provider or final acceptance follows. NextQ862.

## Q-S961-INT-862, use the actual byte-vector glossary fixture field

Register under S96.1 F-X393 from independent remaining-tests source pass1, one test-source defect and zero smells or nitpicks before compilation. The new glossary opaque-child literal uses to_owned and supplies String, while CT_P.extra_xml requires an owned byte vector. INT adopts only converting that literal through as_bytes().to_vec(), preserving exact bytes, insertion position and every assertion. This is an explicit test fixture payload, not a production carrier copy or Source-origin grant.

Keep the old nine passing bodies and product/observer prefix exact. Freeze the correction for affected independent assessment, then qualify the three new bodies only under the actual compiler lease. No compile, runtime, overlap-stage, related-owner or LOCAL credit is inferred from source review. Remaining real-copy/error, final Document reopen, F331, HLD, mutant, scoped and full microscope obligations remain. NextQ863.

## Q-S961-INT-863 and Q-S961-INT-864, qualify actual overlap and glossary inputs

Register under S96.1 F-X393 after independent overlap/glossary fixture contract pass1, two qualification defects and zero smells or nitpicks. Actual remaining1 CHECK, build and catalogue pass, and the complete related-owner body passes. The two other bodies stop before their intended deciding stages.

Q863 retains the real Body parse/evaluate/replay route and selects the returned table_rows container, its actual single row item and that row's two genuine cell children. Corrupt only the second cell child in the cloned negative metadata. Preserve both actual cell premises, same-operation/source custody, exact overlap error and complete package/model atomicity. Do not change expected two cells to one, fabricate a healthy origin or award overlap credit to an earlier error. The first failure was the wrapper-level child assumption, before corruption or replay.

Q864 preserves the real glossary category and supplies its accepted AutoText gallery autoTxt through the existing public constructor. Require the selected gallery explicitly after reopen alongside all original name/category/part/ordinal, complete unchanged glossary bytes, opaque payload, literal expression, rendered body and no-glossary-callback assertions. No category removal, validation bypass, new glossary templating or weakened preservation is authorized. The original construction failure and unvisited stages remain preserved.

Freeze these test-only corrections for independent affected assessment, then run only the corrected cases under the actual compiler lease. No production/API/grammar or full LOCAL credit follows. Remaining final-reopen, real-copy/error, F331, HLD, mutant, scoped and full independent microscope obligations remain pending. NextQ865.

## Q-S961-INT-865, qualify the required A9 archive mismatch before any correction

Register under S96.1 F-X393 from independent A9 control assessment pass1. Four Document controls and two F331 integration controls pass. The copied-header/reference aggregate fails only row31 A9 Z1: whole saved-ZIP SHA suffix13b1e535 is expected while9e78bd05 is observed. The other69 rows and the non-digest row facts agree. No actual failed-row ZIP was exported and no product or preexisting cause is established. This remains an unpassed required control.

INT adopts one finite ordinary public fixture diagnostic in existing Template or released Document tests, not the F379-owned integration source. Preserve the exact authored header bookmark8/HdrMark, original section and range/REF input history, item values one/two and title TITLE. Capture one admitted frozen input ZIP/full SHA and actual public render Result/count/row facts/output ZIP. Qualify that identical input at claim Base6553701b and current fixed source with separate normal source/build receipts. Compare exact entry sets and every uncompressed payload byte/hash, including relationships, content types and properties, before archive encoding. Do not substitute different generated inputs, parsed summaries or guessed XML causes.

No expected digest or49 baseline change, broad70-row replay, extracted legacy controller/function execution, Source/role/grammar expansion or resource witness is authorized. If an unchanged-Base source swap is needed, preserve and restore the complete current source exactly, keep the same tree's exclusive target and obtain independent diagnostic source assessment plus an actual compiler lease first. No diagnostic or field result is inferred before execution. Full F393 LOCAL remains blocked by this control and the other named pending obligations. NextQ866.

## Q-S961-INT-866, import the actual existing cell-content type

Register under S96.1 F-X379. The first tests-only scoped CHECK stops101 before build or body execution with E0432: the integration test imports CellContent from the document module, while the existing type belongs to rdocx_oxml::table. INT adopts only splitting that test import to its actual module. Preserve every fixture, glyph/transform and refusal assertion, and all product bytes. Keep the original source and compiler outcome. No semantic RED or marker observation exists before successful compilation. Corrected scoped qualification and independent implementation review remain required. NextQ867.

## Q-S961-INT-867 and Q-S961-INT-868, close the replay failure and nested-owner coverage gaps

Register under S96.1 F-X393 from independent full microscope pass1, two required coverage defects, zero structural smells and zero nitpicks. No product logic defect was identified. INT adopts both findings without changing the approved public contract.

Q867 qualifies an actual ordinary namespace/import or real publication/parser producer failure at the changed replay boundary. Preserve admitted input, exact existing first error and ordering, complete caller package/model state and applicable disabled/enabled Result correspondence. Callback, foreign-operation finish and final reopen failures do not replace this discriminator. Keep all successful real-copy cases. A fixture that refuses before its intended producer remains unqualified. No new hook, quota, allowance, lower ledger observation or resource witness is authorized.

Q868 selects the existing admitted public nested-owner and known/opaque textbox controls named in the review. Confirm exact current-source membership and actual outcomes, retaining callback, namespace, raw payload, physical owner and reopened literal assertions. Supplement only if source inspection proves those controls do not traverse the changed branch. No unsupported textbox grammar becomes admitted.

Preserve Q865 as a separate unpassed archive control. The Q858 final-reopen body has actually passed in its own source-bound packet, which does not discharge Q867. Freeze any test remediation for independent affected review, obtain the actual compiler lease and record real results. Meaningful mutants, scoped verification, clean full microscope and all final riders remain pending. No LOCAL or provider completion follows this adoption. NextQ869.

## Q-S961-INT-869, install the existing Python test dependency before qualification

Register under S96.1 F-X379. The fresh Base wheel builds successfully, and both pinned Python imports match its extension. Both exact test attempts stop with collection exit4 because the existing test_core.py imports Pillow and it is absent from the isolated environments. No selected body runs and no Python semantic RED is established.

INT adopts installing ordinary cached Pillow offline into those isolated test environments, then rerunning the identical frozen node against the same Native input packages. Preserve the original collection failures, actual wheel/import identities and all fixture/refusal assertions. No network installation, product change, test weakening or successful body inference is authorized. Final Python/current-owner and all other local obligations remain pending. NextQ870.

## Q-S961-INT-870, preserve an honest supplement for the missing Python invocation receipt

Register under S96.1 F-X379 from independent installed baseline evidence pass1, one invocation-traceability defect, zero smells and zero nitpicks. All39 original members authenticate, both semantic RED logs and preceding assertions are supported, and all eight Python outputs equal their Native Base counterparts. The seal lacks exact executed pytest argv and absolute fixture/output environment bindings, which source descriptors cannot replace.

INT adopts one separately sealed post-hoc supplement derived only from retained actual tool-call history. Record exact cwd, interpreter/argv/selector, both environment directory values, original/corrected launch mapping, outcomes and source/input/output hashes. Distinguish contemporaneous facts from reconstructed facts and retain any unrecoverable launch detail as an explicit limit. Preserve the complete original39-member packet. No backdated preflight, invented input guard, automatic rerun or source/expectation change is authorized. Independent affected evidence pass2 reports zero defects, smells and nitpicks and addresses this traceability finding through the separately sealed post-hoc supplement f36ded90. Original seals remain unchanged. Exact launch UTC, full inherited environment, OS process IDs and a contemporaneous input-directory guard remain explicitly unrecoverable. This supplies no fixed GREEN or LOCAL acceptance. NextQ871.

## Q-S961-INT-865, adopt the authenticated local differential method and retain final control debt

INT adopts the ended independent runtime evidence assessment, zero new defects, smells and nitpicks. Both ordinary public diagnostic phases pass on the identical admitted input b01ea858. All11 uncompressed entry payloads and the complete6297-byte output archives are equal, full SHA9e78bd05688e5f4f30bba6f04fbb9754ee03f64d611068ff3503503d17faf58e. Both actual Results are Ok(2), and all seven worker files are restored exactly. This establishes the mismatch as preexisting relative to claim Base6553701b for this bounded witness, without identifying its historical cause.

Explicit local validation-method amendment: accept this independently authenticated same-input complete-package Base/current comparison as F393 differential-preservation evidence for the affected A9 row. Keep the original copied-header/reference aggregate FAILED, expected13b1e535 unchanged and all69 other matching rows recorded. The unavailable failed-row ZIP prevents claiming full byte identity with that historical artifact. This amendment supplies no passing aggregate, expected-value update,49-baseline change or final waiver.

Historical required-control remediation remains S96.1 debt under Q865 before final acceptance. It must identify the intended semantic/package protection and obtain independent review of any eventual correction. No F393 product repair is warranted by an absent Base/current delta. Q867/Q868, meaningful mutants, scoped verification and a clean implementation microscope still block full LOCAL and provider completion. All final rider debt remains. NextQ871.

## Q-S961-INT-865, retain the recovered historical witness and namespace-owner coordination

Independent historical ZIP evidence pass1 authenticates five retained6289-byte outputs with full SHA13b1e535179e6d93fc3f5824e03bb3abe5e6e8a991e8c6d92444bd2091173868. Compared with the current6297-byte diagnostic output, all11 entry names/order and ten payloads are exact. The only difference is word/document.xml: the same71-byte canonical w namespace declaration appears on each of two existing hyperlink starts. All other document bytes, actual expanded names, anchor values, shared header bytes, relationships and remaining members are equal. The expected value is supported by actual historical bytes and must not be dismissed as unexplained staleness.

INT adopts F355 as the existing namespace-owner coordination point for this concrete Q865 case. Its normal design lifecycle must explicitly cover the actual hyperlink start writer before repair, with a sole-plan consumer/acceptance amendment if needed after its full current contract is resumed. That amendment remains pending. First locate the actual insertion stage, writer role, emitted parent frame and generated versus producer-owned declaration provenance. Preserve Source bytes, standalone closure, local producer declarations, foreign/shadowed bindings and every unrelated byte. No opportunistic F393 stripping repair, historical execution or expected/49-baseline update is authorized.

The historical cause commit is not proved. The original aggregate remains FAILED and requires its own actual outcome after normal reviewed RED/GREEN remediation. The accepted F393-local Base/current differential method remains separately valid. Q865 stays final S96.1 debt and is not closed by routing. NextQ871.
