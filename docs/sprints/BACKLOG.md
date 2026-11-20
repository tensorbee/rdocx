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
| X, Cross-cutting | 419 | 340 | 31 | 44 |
| **Total** | **750** | **622** | **31** | **93** |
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

| F-X376 | Keep semantic paragraph properties when merging table cells | S96.1 | M | pending |

| F-X377 | Qualify read-only process snapshots without setuid ownership assumptions | S96.1 | S | pending |

| F-X378 | Remap note and comment references in copied fragment stories | S96.1 | M | pending |

| F-X379 | Preserve inherited numbering when consuming grid-edit cells | S96.1 | M | pending |

| F-X380 | Keep selected fragment story styles and numbering owned | S96.1 | M | pending |

| F-X381 | Preserve selected modern comment metadata during fragment import | S96.1 | M | pending |

| F-X382 | Preserve namespace context through copied comment serialization | S96.1 | M | pending |
| F-X383 | Compare changed text leaves containing XML character references | S96.1 | M | pending |
| F-X384 | Preserve equivalent split text within controls fields and text boxes | S96.1 | L | pending |
| F-X385 | Preserve source correlation for drawing runs at complex field boundaries | S96.1 | M | pending |
| F-X386 | Keep generated empty run properties from creating false resolved revisions | S96.1 | M | approved |
| F-X387 | Track supported run formatting changes within protected owners | S96.1 | L | pending |
| F-X388 | Compare paragraph count and alignment changes inside table cells | S96.1 | M | approved |
| F-X389 | Preserve final paragraph terminators through hyperlink boundary comparison | S96.1 | M | approved |
| F-X390 | Carry supported bookmarked heading boundaries during comparison | S96.1 | M | approved |
| F-X391 | Resolve ordinary tracked note owner removal with actual custody proof | S96.1 | L | approved |
| F-X392 | Make moved footnote reference comparisons safe under exact native identity | S96.1 | L | pending |
| F-X393 | Borrow replay Source bytes without duplicate retained buffers | S96.1 | M | pending |
| F-X394 | Bound saved-body edit work across qualified unchanged blocks | S96.1 | XL | pending |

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
