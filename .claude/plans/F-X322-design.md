# F-X322, Close the Word body baseline residuals at 11 and 24 pt

**Status**: completed
**Sprint**: S96.2
**Size**: M
**Depends on**: F-X290
**Test gate**: differential

Draft revision 4 of 2026-11-13, written under `/design --draft`, answering design contract pass 3 (`DESIGN/F-X322-design-contract-pass-3.md`, sha256 b7f50a91, 1 defect, 3 smells, 1 nitpick, verdict revise). Revision 3 is kept as `DESIGN/rev3/F-X322-design.rev3.md` (sha256 39c68780) with the scripts it changed. Revision 3 answered design contract pass 2 (`DESIGN/F-X322-design-contract-pass-2.md`, sha256 a8dcd512) and the INT's rulings on Q-F322-6 and Q-F322-7. Revision 2 is kept as `DESIGN/rev2/F-X322-design.rev2.md` (sha256 6f11889a) with the scripts it changed, and revision 1 as `DESIGN/rev1/F-X322-design.rev1.md` (sha256 1e28019d). Revision 2 answered design contract pass 1 (`DESIGN/F-X322-design-contract-pass-1.md`, sha256 6f55674e). `DESIGN` is `~/rdocx-temp-custody-20261112/s961-f322-design-1`. No tracked file was changed and nothing was committed.

Pins: canonical `sprint/s96.1` at `d4bf89dd`. Since `8af7366b` it changed only the F-X326 and F-X327 plans and reviews, the backlog and three tracker files, and since `953fd5ba` also `.claude/plans/F-X286-design.md`, so every source, test and HLD line cited here holds, including the backlog anchors `:9115` and `:9470`. Revisions 3 and 4 change only the session package and the plan, so they needed no build. Revision 3's dry run used `/private/tmp/s961-f322-r3-dry`, and revision 4's four extras-state runs used `/private/tmp/s961-f322-r4-*`, each removed with `rm -r` afterwards. Revision 2 ran in two `git archive 8af7366b` exports with their own targets, cargo and rustc 1.97.1, `--locked --offline --jobs 8`, `RUST_MIN_STACK=8388608`, pinned oracle bin first on PATH: `/private/tmp/s961-f322-r2-src` (target `/private/tmp/s961-f322-r2-target`), unmodified apart from the untracked probe example `DESIGN/f322_probe.rs`, and `/private/tmp/s961-f322-r2-cf` (target `/private/tmp/s961-f322-r2-target-cf`), the same plus the counterfactual `DESIGN/counterfactual-r1-own-face.diff` (sha256 91254482). Every `/private/tmp/s961-f322-r2-*` path was removed with `rm -r` afterwards. The deterministic PDFs of the six fixtures at `8af7366b` (`DESIGN/rdocx-8af7366b`) are byte-identical to the revision 1 PDFs at `953fd5ba`, so every "today" value is unchanged.

## Findings of design contract pass 3

| Finding | Where answered | How |
|---|---|---|
| D1 | Which values decide, Simulation, A2, A3, A5, Final differential, `analyze.py`, `decision.py`, `compare.py`, `simulate.py` | Every first-baseline comparison uses the base `0.18`, one twip above the former 0.13: `analyze.py` `BASE_TOL`, the D1, D4 and D7 tolerances in `decision.py`, `compare.py`, and A2, A3 and A5. `simulate.py` adds the ascent quantizers (truncated to twips, rounded to twips, truncated to 0.01 pt) in every combination with the line-height quantizers, 21 models in all. Eight survive the retained 16.114.4 history. Under every one, D2 selects exactly the true rule and the verdict is the true rule, with R4 stopped by D1 alone. Floor and ceiling still select nothing, no refuted model selects a wrong rule, and R3 against R6 still separates by 0.49 pt |
| S1 | Recording and authentication, `session.py`, `extras.py` | The postflight writes `SESSION.json` and `DECISION.json` before the extras. The whole extras step is wrapped so any exception becomes a note, every per-file failure is caught, and `word-16.115/extras` is created before `EXTRAS.json` is written. Tested on scratch copies with a directory where an output is expected, an unreadable output and a missing extras folder: each left the 97 problems and a byte-identical `DECISION.json` |
| S2 | Optional extra exports, `extras.py` | A docx output byte-identical to its input fixture is refused, and its `dcterms:modified` must lie inside the session window. Both facts are recorded with `authenticated` |
| S3 | What the user does | Items 8 and 9 say "F9 (fn+F9 on a Mac keyboard), or Control-click the field and choose Update Field". Item 9 starts with Show formatting marks (Command-8) |
| N1 | What the user does | Item 7 names File Format "Word Document (.docx)" |

## Findings of design contract pass 2

| Finding | Where answered | How |
|---|---|---|
| D1 | Which values decide, Simulation, `decision.py`, `simulate.py` | D3 and the span part of D5 allow `0.25 / (n - 1) + 0.05`, one paint step over the span plus one twip per line. `simulate.py` adds line heights truncated to twips, rounded to twips and truncated to 0.01 pt, and marks refuted every model under which no rule reproduces the four retained 16.114.4 values (K1 82.80, bodies 59.28, 101.28 and 143.04). Two models survive, twip truncation and 0.01 pt truncation at Word's rounded em. Under both, D2 selects exactly the true rule for each of R0 to R6, the verdict is the true rule, and R4 stops at D1. The Carlito fallback repeats D2's rule when D2 alone was unique. `SESSION_PINS.json` and `MANIFEST.sha256` are refreshed |
| S1 | Substitution scope, Approach step 2, Behavior contracts, C3, A8 | Caller bytes are own-face only when the requested name matches one of the face's own family names (name IDs 1, 16 and 21, the existing `physical_requested_family_matches`, `font.rs:2568`). Document-embedded bytes stay own-face unconditionally. A Carlito caller face labelled `Calibri` keeps the Windows split |
| N1 | Substitution scope | A coverage fallback takes the split of the `FontId` it was resolved through |
| N2 | `session.py` | `lpstat -d` runs once. The postflight rechecks every pinned input, now including `session.py`, `extras.py` and `FIXTURES.json` |
| Q-F322-6 | Open questions | Answered: the private `own_face` flag, conditional on S1, with A16 and C10 kept |
| Q-F322-7 | Open questions, Test plan, A9 | Answered: the round trip is compared with an absent-family request, the embedded-against-Carlito assertion stays, and the test asserts that LibreOffice drops the embedding and the altName |
| Extras | Optional extra exports | The session carries F-X327 A7 and F-X329 A11 as optional, non-gating exports, hashed by the preflight and recorded apart by the postflight |

## Findings of design contract pass 1

| Finding | Where answered | How |
|---|---|---|
| D1 | Which values decide, Simulation, A2, A3, A5, Q-F322-1 | Every check compares the first baseline `first` with the em-aware tolerance `0.13 + abs(em - size) * A / size`. `A_fit` and `P_fit` stay as diagnostics. The pitch check uses the end-to-end span. `DESIGN/simulate.py` feeds unrounded and grid-rounded Word-like inputs through the unchanged analysis and decision, which select exactly the true rule for each of R0 to R6 |
| D2 | Approach step 4, Consumer map, A10, A14, Expected test pin changes | At-least and gridded lines go through `measure_word_line`. Their baseline moves and their height is kept. Only exact spacing is unchanged. The F-266c digest and every other moving pin are listed from the counterfactual run |
| D3 | Substitution scope, Behavior contracts, C3, A8, A9, Expected test pin changes, Q-F322-7 | A face found through the requested family's own name, or from bytes supplied for that name (document-embedded fonts, caller font bytes under that label), takes the rule on its own tables. A byte-free caller alias, a built-in substitute and a generic fallback keep the Windows split. In `public_authored_theme_and_fonts_match_pinned_word_resolution` the embedded-against-Carlito assertion passes under the rule. Its LibreOffice round-trip assertion moves, because LibreOffice drops the embedded font, and Q-F322-7 asks the INT how to restate it |
| S1 | Which values decide, `decision.py` | One `verdict` and a boolean per check. Missing and unidentified pages fail. The 80 decisive pages come from the plan and are enforced. D6 and D7 move by the probed rule's own units |
| S2 | Recording and authentication, `session.py` | The postflight refuses a page whose embedded face differs from the plan, which is how a silent substitution shows, and refuses when the preflight had any problem |
| S3 | Expected test pin changes | `DESIGN/carlito_inventory.py` derives 275 candidate tests mechanically. The counterfactual run, rule on against rule off over 5117 outcomes, names exactly seven that move |
| S4 | Construction sites | The carrier is private to `FontManager` and travels with the `FontId`. No construction site changes. Each site's disposition is the request that resolved its `FontId` |
| S5 | Carlito-only fallback | Pre-registered per-face consistent sets and a Carlito decision, with R6 as the narrowest rule that still moves Carlito |
| S6 | Public surface, Dependency readiness | The private carrier removes the `TextSegment` source break. F-X322 adds nothing to F-X321's break inventory. The rendering change of `FontManager::word_line_metrics` for own-face requests is listed for F-X321's release notes |
| S7 | Final differential | `DESIGN/compare.py` compares rdocx with Word page by page with the A5 tolerance, plus K1 and the three labels. Validated on simulated Word |
| N1 | Root cause candidate | Signs restated as prediction minus Word |
| N2 | Test matrix C1 | C1 extends `synthetic_word_metric_font` to take arbitrary `hhea`, Windows and typo values |
| N3 | A3, D7 | Both use the A5 tolerance |
| N4 | Recording and authentication, user steps | Word must not be running. The default printer is recorded. Save As and file access notes added |
| N5 | `session.py` | `pdfinfo -isodates` |
| N6 | `MANIFEST.sha256` | Scripts run with `-B`, and `__pycache__` is removed and not listed |
| N7 | `analyze.py` | Every inventory file with equal tables is recorded |
| N8 | D5, The two residuals, Public surface | D5 scales by the face's units per em. K1 lays out on Word's A4 and rdocx's Letter. Nothing reaches Python or WASM |
| Q-F322-1 to Q-F322-5 | Open questions, Ownership transfer, HLD impact | The INT's rulings are recorded and applied. Q-F322-6 asks the INT to confirm the smaller carrier, Q-F322-7 how to restate the LibreOffice round-trip assertion the D3 ruling moves |

## Problem

Q-S961-INT-31 withdrew the F-X290 body baseline rule because the Word 16 measurement in `crates/rdocx/tests/regression_test.rs:46563` (`word_line_height_regressions::a_first_line_puts_its_baseline_where_word_draws_it`) puts the Calibri 48 pt first baseline 45.80 pt below the top margin, 0.10 pt from today's 45.703125 and 0.79 pt from the rule's 46.59375. The withdrawal reopened two residuals, which F-X322 owns under Q-S961-INT-35 and the ownership transfer below.

### The two residuals today

Measured by `DESIGN/measure_pdf.py` on today's deterministic PDFs and on the retained Word 16.114.4 (26110224) exports. The Word values are history under Q-S961-INT-34, not acceptance evidence.

| Case | Source | rdocx today | Word 16.114.4 | rdocx minus Word |
|---|---|---:|---:|---:|
| 11 pt first line (K1) | `F290-LEGACY-OT-ON.docx` sha256 fc6a4671, Carlito 11, `line` 259 auto, no `sectPr`, so Word lays it on its default A4 and rdocx on Letter, top margin 72 on both | 82.4736328125 | 82.80 (em 11.04) | -0.3263671875 |
| 24 pt saved line, body 0 | `native-line-style-enabled-explicit-defaults.docx` sha256 49931a43, Carlito 24, mode 12, `line` 278 auto, after 8 pt, top 36 | 58.8515625 | 59.28 | -0.4284375 |
| 24 pt saved line, body 1 | same | 100.787109375 | 101.28 | -0.492890625 |
| 24 pt saved line, body 2 | same | 142.72265625 | 143.04 | -0.31734375 |
| Label 2 lower edge (Poppler yMax) | same | 62.242187 | 62.68896 | -0.446773 |
| Label 3 lower edge, the F-X290 A4 metric | same | 104.177735 | 104.68896 | **-0.511225** |
| Label 4 lower edge | same | 146.113285 | 146.44896 | -0.335675 |
| Calibri 48 first baseline below the margin | the regression test, Word 16.113 (16.113.26091433) | 45.703125 | 45.80 | -0.096875 |

The saved-line pitch is 41.935546875 pt in rdocx and Word's steps are 42.00 and 41.76, that pitch on a 0.24 pt paint grid, so the residual is the first baseline offset. Label 3 fails the unchanged 0.5 pt bound by 0.011225 pt.

### Root cause candidate, from font tables

`DESIGN/font_inventory.jsonl` (`DESIGN/font_metrics.py`) holds the vertical tables of every bundled face, every font Word 16.115 ships in its `DFonts` folder, the installed and Apple copies of Carlito and the macOS Times New Roman.

| Face | `hhea` asc, desc, gap | OS/2 win asc, desc | OS/2 typo asc, desc, gap |
|---|---|---|---|
| Carlito (repo, installed, sha256 b4ff23ba) | 1536, -512, 452 | 1950, 550 | 1536, -512, 452 |
| Calibri (Word 16.115 DFonts, sha256 ea801e1f) | **1950, -550, 0** | 1950, 550 | 1536, -512, 452 |

Calibri's `hhea` equals its Windows metrics. Carlito copies Calibri's Windows and typographic values but not its `hhea`. Word 16.114.4 put physical Carlito's baseline 1988/2048 em down: at Word's 11.04 pt em, 1988 units paint at the grid point 82.80 and 1950 units would paint at 82.56, and for the three saved-line bodies the 1988 unit prediction minus Word is +0.017, -0.048 and +0.128 with the unchanged 2500 unit pitch. 1988 is Carlito's `hhea` ascender plus line gap. The Word 16.113 Calibri 48 pt measurement used real Calibri, whose `hhea` split is 1950, and the `("Carlito", 45.80)` row of the test copies the Calibri value (PR 225 measured only Calibri and Arial at 48 pt, which pass 1 confirmed from the PR and the blame). So that measurement contradicts applying Carlito's own `hhea` to text that requested Calibri and got Carlito as a substitute. It does not contradict an `hhea` split on a face requested by its own name. The Word 16.115 session decides it.

## Ownership transfer, Q-F322-4

Under the INT's ruling the K1 11 pt residual and the label 3 obligation of F-X290 A4 move from F-X290 to F-X322, which removes the cycle between the two final acceptances. F-X290 keeps its three legacy kerning and superscript cases and its other rows. The INT writes the F-X290 dependency-prefix checkpoint at F-X322's claim. Wording for the INT to apply:

- F-X290 backlog entry (`docs/hld/14-development-backlog.md:9115`), appended: "Under Q-F322-4 the saved-line label 3 lower-edge obligation of A4 (0.511225 pt against 0.5 pt) and the K1 11 pt first-line residual move to F-X322, which owns their repair and their Word 16.115 qualification. F-X290 no longer waits on them."
- F-X322 backlog entry (`:9470`), appended: "Under Q-F322-4 F-X322 owns the saved-line label 3 obligation of F-X290 A4 and the K1 11 pt first-line residual, with the unchanged 0.5 pt label bound and the Word 16.115 pin of Q-S961-INT-34."
- F-X290 plan, section "Body baseline rule withdrawal", a closing sentence: "The 11 pt first line residual and the saved-line label 3 gap move to F-X322 under Q-F322-4."

## Spec reference

- `docs/hld/08-rendering-spec.md`, "Text in a shape" (`:649`), the Word line metric paragraph (`:713` to `:735`), the `word_line_metrics` policy.
- `docs/hld/08-rendering-spec.md`, "Finite Word compatibility shaping and body metrics" (`:1067`), the paragraph "Ordinary body paragraphs keep the existing Word tuple split" (`:1082` to `:1085`).
- `docs/hld/12-testing-strategy.md`, "The Word render fidelity gate" (`:3372`) and "Finite Word compatibility metric qualification" (`:3424`, body controls at `:3439` to `:3442`).
- `.claude/plans/F-X290-design.md`, "Body baseline rule withdrawal, 2026-11-12" and acceptance row A4.

## Candidate rules

Every rule reads only font table fields. None uses a fitted constant, a size, a grid or a font name. Each gives A, the design units from line top to baseline of one single line, and holds the existing total T. With `W = winAscent + winDescent`, `H = hhea ascender + abs(hhea descender) + hhea lineGap` and the existing external leading `L = max(0, H - W)`, the existing total is `T = W + L = max(W, H)`. Below the baseline is `T - A`, so a line of one face keeps its height, pitch and widths. Faces on the existing `USE_TYPO_METRICS` branch, or with OS/2 codepage bits 17 to 20 (the CJK branch of `WordLineUnits::of`, `crates/oxml-layout/src/font.rs:1314`), keep that branch under every rule.

| Rule | A in design units | Statement |
|---|---|---|
| R0 | `winAscent + L` | No change. Today's rule |
| R1 | `hhea ascender + hhea lineGap` when `H >= W`, else R0 | The governing extent places the baseline |
| R2 | `T - abs(hhea descender)` | The `hhea` descender is what lies below |
| R3 | `min(T, max(R0, hhea ascender + hhea lineGap))` | The larger of the two ascents |
| R4 | `typo ascender + typo lineGap` when the typo total equals T, else R0 | The typographic split |
| R5 | `hhea ascender + hhea lineGap` | The `hhea` split, unconditionally |
| R6 | `hhea ascender + hhea lineGap` when `H == W`, else R0 | Added in revision 2. The narrowest rule that still moves Carlito, the equality guard of the withdrawn F-X290 rule |

### Substitution scope, revised for D3

A run's `FontId` is resolved once per request key, the requested family with bold and italic (`FontManager::resolve_font_inner`, `font.rs:2946`, one `LoadedFont` per key at `:3207`). The rule applies to a `FontId` whose request found its face through the requested family itself.

| How the face was found in `resolve_font_inner` | Example | Split |
|---|---|---|
| Caller font bytes registered under the requested family or label (`caller_families`, `caller_aliases`), when the requested name is one of the face's own family names (name IDs 1, 16 or 21, `physical_requested_family_matches`, `font.rs:2568`) | `to_pdf_with_fonts` Carlito bytes labelled `Carlito` | The rule, on the face's own tables |
| Caller font bytes under a label that is not one of the face's family names (pass 2, S1) | Carlito bytes labelled `Calibri`, as in `crates/rdocx/src/document.rs:81279` and `crates/rdocx-py/tests/test_rendering_threads.py:2030` | Windows split. A caller label is rdocx-only, and the face's own names say it stands in for Calibri |
| Document-embedded font bytes for the requested family (`embedded_aliases`) | Carlito bytes embedded as `Corpus Sans` | The rule, on the face's own tables. Word lays text out with the embedded bytes themselves |
| The font database by the requested family name | `Carlito`, or `Calibri` where real Calibri is installed | The rule |
| A byte-free caller alias to another family (`explicit_alias_map`) | `Foo` aliased to `Carlito` | Windows split. The caller declared a substitute |
| The built-in metric table and generic fallbacks (`map_font_name`, `font.rs:4646`, and the generic list) | `Calibri`, `Helvetica` or `Segoe UI` in deterministic mode | Windows split. A metric-compatible substitute shares the Windows metrics of the face it stands for, not its `hhea` |
| Coverage fallback (`font_covering`, `font.rs:2849`) | A character the requested face lacks | The split of the `FontId` it was resolved through (pass 2, N1). A broad-coverage family present by name is own-face. One absent in deterministic mode falls through the generic list to a substitute `FontId` and keeps the Windows split |

S-phys, every run on its physical face, moves Calibri 48 pt text in deterministic mode to 46.59375, 0.79 pt from Word, and stays excluded.

### Predicted first baseline below the line top, single spacing, nominal size, in points

Carlito: R1 to R6 agree, because its `hhea` total equals its Windows total and its typo values equal its `hhea`. The difference is `38 * size / 2048`.

| Size | R0, today | R1 to R6 | Difference |
|---:|---:|---:|---:|
| 8 | 7.6172 | 7.7656 | +0.1484 |
| 9 | 8.5693 | 8.7363 | +0.1670 |
| 10 | 9.5215 | 9.7070 | +0.1855 |
| 10.5 | 9.9976 | 10.1924 | +0.1948 |
| 11 | 10.4736 | 10.6777 | +0.2041 |
| 12 | 11.4258 | 11.6484 | +0.2227 |
| 13 | 12.3779 | 12.6191 | +0.2412 |
| 14 | 13.3301 | 13.5898 | +0.2598 |
| 16 | 15.2344 | 15.5312 | +0.2969 |
| 18 | 17.1387 | 17.4727 | +0.3340 |
| 20 | 19.0430 | 19.4141 | +0.3711 |
| 24 | 22.8516 | 23.2969 | +0.4453 |
| 28 | 26.6602 | 27.1797 | +0.5195 |
| 36 | 34.2773 | 34.9453 | +0.6680 |
| 48 | 45.7031 | 46.5938 | +0.8906 |
| 60 | 57.1289 | 58.2422 | +1.1133 |
| 72 | 68.5547 | 69.8906 | +1.3359 |

Real Calibri in Word: every rule except R4 gives 1950 units, 45.7031 at 48 pt. R4 gives 1988, 46.5938. In rdocx deterministic mode Calibri is a substitute, so every candidate keeps 45.703125.

Faces that separate the rules, shipped with Word 16.115, at 48 pt (Wide Latin at 36 pt):

| Face | R0 | R1 | R2 | R3 | R4 | R5 | R6 |
|---|---:|---:|---:|---:|---:|---:|---:|
| Constantia | 45.703 | 46.641 | 46.641 | 46.641 | 46.641 | 46.641 | 46.641 |
| Candara | 45.703 | 45.375 | 45.375 | 45.703 | 45.375 | 45.375 | 45.375 |
| Calisto MT Bold | 45.797 | 41.391 | 41.391 | 45.797 | 45.797 | 41.391 | 45.797 |
| Goudy Old Style Italic | 48.281 | 46.219 | 46.219 | 48.281 | 46.219 | 46.219 | 48.281 |
| Consolas | 44.156 | 43.852 | 43.852 | 44.156 | 43.852 | 43.852 | 43.852 |
| Mistral | 43.312 | 43.312 | 46.641 | 43.312 | 43.312 | 36.164 | 43.312 |
| Wide Latin, 36 pt | 34.717 | 34.717 | 36.721 | 34.717 | 34.717 | 28.406 | 34.717 |
| Baskerville Old Face | 42.305 | 42.305 | 42.750 | 42.305 | 42.305 | 36.000 | 42.305 |
| Arial, Cambria, Times New Roman (controls) | 45.023, 45.609 and 44.812 under every rule | | | | | | |
| Stencil (known exception, reported only) | 43.594 | 43.594 | 43.805 | 43.594 | 43.594 | 34.922 | 43.594 |

The full table is `DESIGN/PREDICTIONS.json` (sha256 b9a978e7). Every pair of rules differs by at least 0.49 pt on some decisive page (R3 against R6, Candara at 72 pt), and every other pair by at least 1.40 pt.

In rdocx's bundled faces the rules differ only for Carlito (all four styles, R1 to R6 give 1988) and for Selawik requested by name (R2 gives 2293 and R5 gives 2027 against 2210). So the deterministic product outcome depends on whether Word puts Carlito at 1950 or 1988. The other faces decide which documented rule rdocx states and tests with synthetic faces.

### Predicted residuals against the retained 16.114.4 history

Under any of R1 to R6, measured on the counterfactual build (`DESIGN/rdocx-cf-r1`) against the same Word 16.114.4 values: K1 82.677734 (-0.1223), saved-line bodies 59.296875, 101.23242 and 143.16797 (+0.0169, -0.0476, +0.1280), labels 62.6875, 104.623045 and 146.558595 (-0.0015, -0.0659, +0.1096), Calibri 48 unchanged at 45.703125.

## Word 16.115 measurement protocol

Installed Word, read from `/Applications/Microsoft Word.app/Contents/Info.plist` without launching it: `CFBundleShortVersionString` 16.115, `CFBundleVersion` 16.115.26110837, plist sha256 34e77823. macOS 26.6.2 (25G83). Pinned Poppler 26.01.0 (`pdftotext`, `pdfinfo`) from `~/.local/share/rdocx-oracles/bin`.

### Fixtures, unchanged from revision 1

`DESIGN/generate_fixtures.py` writes four packages with deterministic bytes and the page plan `DESIGN/fixtures/FIXTURES.json` (sha256 5c526255). Each page is one face, size and spacing. Each paragraph sets the same font and size on its run and its paragraph mark. Letter page, 1 inch margins, no header, no grid, no theme fonts, compatibility mode 15 unless stated.

| File | sha256 | Pages | Content |
|---|---|---:|---|
| `F322-CARLITO.docx` | 9c1d15a6 | 31 | Carlito stacks at 8, 9, 10, 10.5, 11, 12, 13, 14, 16, 18, 20, 24, 28, 36, 48, 60 and 72 pt at `line` 240, stacks at 11, 24 and 48 pt at `line` 259 and after 160, `line` 278 and after 160, and `line` 360, a wrapping paragraph at 11, 24 and 48 pt, and a Carlito plus Calibri line at 24 and 48 pt |
| `F322-CALIBRI.docx` | cee04984 | 31 | The same pages in Calibri, the mixed pages with Carlito second |
| `F322-CARLITO-M12.docx` | 38ea1b8e | 4 | Compatibility mode 12: Carlito 11, 24 and 48 pt at `line` 240, and 24 pt at `line` 278 and after 160 |
| `F322-FACES.docx` | df067b34 | 52 | Constantia, Candara, Calisto MT Bold, Goudy Old Style Italic, Consolas, Mistral, Wide Latin, Baskerville Old Face, Stencil, Arial, Cambria, Times New Roman and Aptos at 24, 48 and 72 pt (Wide Latin 24, 36 and 48) at `line` 240, and each at 24 pt with `line` 278 and after 160 |
| `F290-LEGACY-OT-ON.docx` | fc6a4671 | 1 | The retained K1 source, byte-identical |
| `native-line-style-enabled-explicit-defaults.docx` | 49931a43 | 1 | The retained saved-line source, byte-identical |

The faces Word is expected to embed are in `DESIGN/predictions_faces.py`. Every planned face has fsType 0x0008, so Quartz embeds it (pass 1).

### What the user does

One ordered list, about twenty minutes with the optional extras. Every file opens from `DESIGN`. The six F-X322 files are required. Items 7 to 10 are optional, non-gating exports for F-X327, F-X329 and F-X320, and the session still decides F-X322 without them.

1. Quit Word. In `DESIGN`, run `PATH=$HOME/.local/share/rdocx-oracles/bin:$PATH python3 -I -B session.py preflight`. It prints `preflight: READY`, or numbered problems with what to do about each.
2. Start Word 16.115. For each file below, in order: open it, change nothing, do not convert compatibility mode, choose File, Save As, "On My Mac" if the sheet offers online locations, File Format PDF, "Best for printing", save under the same name, then close with Don't Save. If Word shows a "Grant File Access" sheet, grant access to the folder, which does not change the output.
   1. `fixtures/F322-CARLITO.docx` to `word-16.115/`
   2. `fixtures/F322-CALIBRI.docx` to `word-16.115/`
   3. `fixtures/F322-CARLITO-M12.docx` to `word-16.115/`
   4. `fixtures/F322-FACES.docx` to `word-16.115/`
   5. `fixtures/F290-LEGACY-OT-ON.docx` to `word-16.115/`
   6. `fixtures/native-line-style-enabled-explicit-defaults.docx` to `word-16.115/`
   7. Optional, F-X327 A7. `extras-fixtures/pd-even-setting-off-2page.docx`: save the PDF to `word-16.115/extras/`. Then the one toggle-and-save step: double-click the header, tick and then untick "Different Odd & Even Pages", close the header, choose File, Save As, switch File Format back from PDF to "Word Document (.docx)", and save as `word-16.115/extras/pd-even-setting-off-2page-word.docx`. Close.
   8. Optional, F-X329 A11 W1. `extras-fixtures/fx329-w1-input.docx`: on each page double-click the header, select all in it, update its fields with F9 (fn+F9 on a Mac keyboard), or Control-click the field and choose Update Field, then close the header. Save As "Word Document (.docx)" to `word-16.115/extras/fx329-w1-word.docx`. Close. No PDF.
   9. Optional, F-X329 A11 W2. `extras-fixtures/fx329-w2-input.docx`: first turn on Show formatting marks (Command-8), so the section break is visible. Click at the start of `item`, shift-click after `end of the copied range` so the selection includes the section break, copy, click at the start of `after`, paste. Then on each page double-click the header, select all, update its fields with F9 (fn+F9 on a Mac keyboard), or Control-click the field and choose Update Field, and close the header. Save As "Word Document (.docx)" to `word-16.115/extras/fx329-w2-word.docx`. Close. No PDF.
   10. Optional, F-X320 A9c. Open `extras-fixtures/fx320-word-comment-candidate.docx`.
       - If Word says it found unreadable content and asks whether to recover the contents, click No, so Word does not repair the file. Then, in Terminal in `DESIGN`, run `touch word-16.115/extras/fx320-repair-offered.txt`, and save nothing else for this item.
       - Otherwise change nothing. Do not reply, resolve, reopen or delete a comment, and do not edit the text. Click Comments at the right of the ribbon, or choose Review, then Show Comments, so the comment pane shows. If the pane shows the thread collapsed, click it to expand it.
       - In Terminal in `DESIGN`, run this one command. It writes the three questions to `word-16.115/extras/fx320-word-observation.txt` and opens the file in TextEdit:

         `printf '1. How many comments and replies does the thread show: \n2. Which text is the comment anchored to: \n3. Does the comment show as resolved: \n' > word-16.115/extras/fx320-word-observation.txt && open -e word-16.115/extras/fx320-word-observation.txt`

         After each colon, type what the comment pane shows, in your own words. For example: "one comment and one reply", the highlighted text the comment points to, and "yes" or "no" with the label Word shows. Save with Command-S, and close TextEdit.
       - Back in Word, choose File, Save As, "Word Document (.docx)", and save as `word-16.115/extras/fx320-word-comment-candidate-word.docx`. Close. No PDF.
3. Quit Word. With the same PATH, run `python3 -I -B session.py postflight`. It prints `postflight: DONE` with the verdict and the count of extras recorded, or numbered problems.

Word for Mac substitutes a missing font silently, so the user is not asked to watch for it. The postflight detects it from the embedded faces. Items 7 to 9 repeat the steps in the F-X327 plan (A7) and the F-X329 plan (W1 and W2), item 9 also records the F-X331 A11 observation of which body paragraph holds the bookmark, item 10 runs the F-X320 plan's A9c Word check with the user's written observation of the comment pane, and the PDF of item 7 records what page 2's header shows without the user having to check it.

### How the values are read

`DESIGN/measure_pdf.py` interprets every page content stream, including form XObjects, and records each text-showing operator with its text-matrix baseline down from the page top, its effective em, the font descriptor and the embedded subset's `hhea` and PostScript name. Each record is joined to the pinned Poppler `pdftotext -bbox` word whose lower edge equals the baseline plus the descriptor descent times the em. That join residual is the oracle cross-check, below 5e-7 pt on every joined word of today's rdocx PDFs and of the retained Word PDFs.

`DESIGN/analyze.py` joins each PDF page to the plan by file stem and page number and reports for each page `first`, the first body baseline minus the 72 pt top margin, the observed em, the line count, the end-to-end pitch `P_span = (last - first) / (n - 1)`, and as diagnostics the least-squares `A_fit` and `P_fit`. It identifies each embedded face by PostScript name and `hhea` against the inventory and records every file with those tables (N7). `face_ok` is false when an embedded family is not the planned one. For each rule it predicts A at the nominal size, which is what rdocx paints, with the A5 tolerance `0.18 + abs(em - size) * A / size`. Its base is half a 0.24 pt paint step plus one twip, because Word may quantize the ascent to twips before it rounds the position (pass 3), and its second term is Word's measured em rounding (11 pt paints at 11.04).

### Which values decide

`DESIGN/decision.py` applies these checks and writes `word-16.115/DECISION.json`. The decisive pages come from the plan alone: every `line` 240 page except Stencil and Aptos, 80 pages. Aptos is on the typographic branch. Stencil is the known exception.

| ID | Check | Pages | Pass |
|---|---|---|---|
| D1 | Calibri 48 pt `first` against 45.703125 with the A5 tolerance | `F322-CALIBRI` page 15 | Within. A miss stops the story at an INT question |
| D2 | For each rule, every decisive page's `first` within its A5 tolerance of the rule | 80 decisive pages, all present and identified | Exactly one consistent rule |
| D3 | `P_span` within `0.25 / (n - 1) + 0.05` of `T * size / upm * line / 240 + after` at the nominal size or at the observed em, one paint step over the span plus one twip per line | Every stack except Stencil | All within. T is unchanged by every rule |
| D4 | `first` at `line` 259, 278 and 360 equal to the `line` 240 value of the same face and size, with the A5 tolerance | Every spacing page except Stencil | All within. Proportional extra space stays below the first baseline |
| D5 | Mixed page `first` within tolerance of the greater ascent, and `P_span` within `0.25 / (n - 1) + 0.05` of the greater ascent plus the greater descent in the face's own units per em, under the probed rule. A 38 unit split change is 0.445 pt per line at 24 pt, so the span still separates the rules | The 4 mixed pages | All within |
| D6 | Saved-line label lower edges against today's rdocx moved by the probed rule's Carlito units | Saved-line source | Each within 0.5 pt |
| D7 | K1 baseline against today's rdocx moved the same way, with the A5 tolerance | K1 source | Within |

The probed rule is the D2 selection, or R0 when there is none. `verdict.rule` is the selected rule only when the session has no problem, D1 holds, all 80 decisive pages are present and identified, D3, D4 and D5 pass and D2 has exactly one rule. Otherwise it is empty and `verdict.reasons` lists why. D6 and D7 are acceptance values reported beside the verdict, not selection gates. `D2_one_step_consistent` repeats D2 with one whole 0.24 pt step in place of the 0.18 base, as a diagnostic only, so a Word that floors or ceils to its grid still reports its answer to the INT.

**Carlito-only fallback (S5).** `carlito_fallback` uses only the Carlito and Calibri decisive pages. Its outcome is `carlito-hhea` when every Carlito page is consistent with 1988 units and every Calibri page with 1950, `carlito-windows` when both are consistent with 1950, and `undecided` otherwise. When D2 alone named one rule, `recommended` repeats it (pass 2, D1), so a verdict stopped by another check still carries D2's answer. Otherwise, when the outcome is `carlito-hhea`, the pre-registered recommendation is R6, the narrowest rule that moves Carlito, for the INT to approve, and when it is `carlito-windows` it is R0, no product change. `consistent_by_face` lists the consistent rules of every face, so an exotic face that follows no rule is visible on its own.

**Stencil (Q-F322-5).** Its pages are measured and reported in `stencil`, outside D2, D3, D4 and every A-ID.

### Simulation of the decision, D1 of passes 1, 2 and 3

`DESIGN/simulate.py` writes the shows Word would produce for every fixture page and both retained sources under each true rule R0 to R6 and each model, and runs the unchanged `analyze.py` and `decision.py` on them. A model names the em Word lays out at (nominal, or rounded to the 0.24 pt grid as 11 pt paints at 11.04), how it quantizes the first line's ascent and each line height before positioning (none, truncated to twips, rounded to twips, truncated to 0.01 pt), and how it paints the position. A model is refuted when no rule reproduces all four retained Word 16.114.4 values under it: K1 at 82.80 and the saved-line bodies at 59.28, 101.28 and 143.04. `DESIGN/SIMULATION.json` (sha256 ac81e026), with the base tolerance 0.18:

| Model, ascent quantizer, line-height quantizer | Retained values reproduced by | Status | D2 for each true rule | Verdict |
|---|---|---|---|---|
| Unrounded, nominal size, none, none | none | Refuted, the idealized control | Exactly the true rule | The true rule, R4 stops at D1 |
| Rounded em, nearest grid point, none, none | none (body 2 paints at 143.28) | Refuted | Exactly the true rule | The same |
| Nominal layout, nearest grid point, none, none | none | Refuted | Exactly the true rule | The same |
| Rounded em, floor to the grid, none, none | none | Refuted | Empty | Stop, `D2_one_step_consistent` names the true rule |
| Rounded em, ceiling to the grid, none, none | none | Refuted | Empty | Stop, the same |
| Nominal layout, none, twips truncated | none (K1 paints at 82.56) | Refuted | Exactly the true rule | The true rule, R4 stops at D1 |
| Rounded em, none, twips rounded | none | Refuted | Exactly the true rule | The same |
| Rounded em, none, twips truncated | R1 to R6 | **Unrefuted** | Exactly the true rule | The same |
| Rounded em, none, 0.01 pt truncated | R1 to R6 | **Unrefuted** | Exactly the true rule | The same |
| Rounded em, twips truncated, none | R1 to R6 | **Unrefuted** | Exactly the true rule | The same |
| Rounded em, twips truncated, twips truncated | none (body 1 paints at 101.04) | Refuted | Exactly the true rule | The same |
| Rounded em, twips truncated, twips rounded | R1 to R6 | **Unrefuted** | Exactly the true rule | The same |
| Rounded em, twips truncated, 0.01 pt truncated | R1 to R6 | **Unrefuted** | Exactly the true rule | The same |
| Rounded em, twips rounded, none | none | Refuted | Exactly the true rule | The same |
| Rounded em, twips rounded, twips truncated | R1 to R6 | **Unrefuted** | Exactly the true rule | The same |
| Rounded em, twips rounded, twips rounded | none | Refuted | Exactly the true rule | The same |
| Rounded em, twips rounded, 0.01 pt truncated | none | Refuted | Exactly the true rule | The same |
| Rounded em, 0.01 pt truncated, none | none | Refuted | Exactly the true rule | The same |
| Rounded em, 0.01 pt truncated, twips truncated | R1 to R6 | **Unrefuted** | Exactly the true rule | The same |
| Rounded em, 0.01 pt truncated, twips rounded | none | Refuted | Exactly the true rule | The same |
| Rounded em, 0.01 pt truncated, 0.01 pt truncated | R1 to R6 | **Unrefuted** | Exactly the true rule | The same |

All rows other than the first five paint to the nearest grid point at Word's rounded em, unless the row says nominal. `summary` in `SIMULATION.json` records, over the eight unrefuted models: every one selects exactly the true rule, every verdict is the true rule except R4, which stops at D1 alone, and `carlito_fallback.recommended` repeats the true rule. Over the refuted models it records that none selects a wrong rule (`refuted_models_select_nothing_or_the_true_rule`), with floor and ceiling selecting nothing. `R3_against_R6_largest_gap_pt` is 0.4921875. Under the eight unrefuted models the worst first-baseline error beyond the em term is 0.145 pt, inside the 0.18 base, and twice the base, 0.36 pt, stays below the 0.49 pt gap. With revision 3's base of 0.13, the model with the ascent truncated to twips and the line height truncated to 0.01 pt selected nothing (pass 3). All eight unrefuted models reproduce the history only with R1 to R6, not R0, which is the history the session re-measures.

### Recording and authentication

`session.py preflight` refuses when Word is running or is not 16.115.26110837, when a fixture, a planned font file or a session input differs from its hash (`DESIGN/SESSION_PINS.json`, sha256 9a7a9427 after the F-X320 step 10 refresh, earlier 7e26114a, pinned to `d4bf89dd`, pins `session.py`, `extras.py`, the analysis scripts, the inventory, the plan `fixtures/FIXTURES.json` and today's rdocx reference result `rdocx-8af7366b/RESULT.json`, and lists the extra fixtures), when Poppler is not 26.01.0, or when `word-16.115` already holds a PDF. It records Word's version, build and plist sha256, macOS, Python, Poppler, the time zone, the default printer (`lpstat -d`, run once, today "no system default destination") and every fixture, font and input hash in `PREFLIGHT.json`. The postflight rechecks every one of those inputs against the preflight's record.

`session.py postflight` refuses when `PREFLIGHT.json` is missing or had problems, when Word is running or changed build, when a fixture or input changed, when a PDF is missing, carries a producer other than this macOS build's Quartz PDFContext (Word for Mac writes no Creator), was created outside the window between preflight and postflight (read with `pdfinfo -isodates`), or has a page count other than the plan, when any planned page has no measured line, embeds a face other than the planned one or embeds tables not in the inventory, and when the K1 or saved-line text did not embed Carlito. It writes `SESSION.json`, `shows.jsonl`, `RESULT.json` and `DECISION.json`. The INT copies `word-16.115` into custody and records the sha256 of `SESSION.json` and `DECISION.json` in the revision that approves the rule.

A dry run in `/private/tmp/s961-f322-r3-dry`, with today's rdocx PDFs standing in for Word, passed the preflight and was refused by the postflight with 97 numbered problems: every PDF on producer and creation date, and 85 pages for embedding Carlito or a Liberation face where the plan names Calibri, Constantia, Arial or another face. That is the silent-substitution check working on real substitutes. With two stand-in extras added, the 97 problems were unchanged, `EXTRAS.json` recorded both with their facts and two notes (not Quartz, not saved by Word), and none of them reached `SESSION.json` or `DECISION.json`.

Revision 4 repeated the postflight on four scratch copies in `/private/tmp/s961-f322-r4-*` (`DESIGN/validation/extras-states`): stand-in extras copied from their inputs, a directory where `fx329-w1-word.docx` is expected, that output unreadable (`chmod 000`), and the whole `word-16.115/extras` folder removed after the preflight. Each wrote `SESSION.json` (with `extras_sha256`) and a byte-identical `DECISION.json` (sha256 7bc9f960) with the same 97 problems. The extras notes were the copy refusals (byte-identical to the input, `dcterms:modified` 2013-12-23 or absent, Application not Microsoft), `OSError: not a regular file`, and `PermissionError`. The missing folder was recreated and its `EXTRAS.json` lists every output as absent.

### Optional extra exports, F-X327 A7, F-X329 A11 and F-X320 A9c

`DESIGN/extras.py` carries them. Its fixtures are byte-identical copies in `DESIGN/extras-fixtures/`: `pd-even-setting-off-2page.docx` (sha256 ee571ddf) from `s961-f324-f327-design-1/fixtures`, and `fx329-w1-input.docx` (6c2222ba) and `fx329-w2-input.docx` (3be380c7) from `s961-f320-f329-design-1/word-fixtures`. The preflight hashes them and notes stale files in `word-16.115/extras/`, printing any finding as a note that never refuses the F-X322 session. The postflight records each expected output that exists in `word-16.115/extras/EXTRAS.json` and puts that file's hash in `SESSION.json`:

| Output | Owner | Authenticated by | Facts recorded |
|---|---|---|---|
| `pd-even-setting-off-2page.pdf` | F-X327 A7 | sha256, written inside the session window, Quartz producer of this macOS build | Page count and each page's text, and whether page 2 shows "Odd header" |
| `pd-even-setting-off-2page-word.docx` | F-X327 A7 | sha256 different from its input, file time and `dcterms:modified` inside the window, `docProps/app.xml` Application from Microsoft | Each section's header references with their parts, whether an `even` reference is kept, and `w:evenAndOddHeaders` absent, on or off |
| `fx329-w1-word.docx`, `fx329-w2-word.docx` | F-X329 A11 W1, W2 | The same, each against its own input | Header part count, which part each section names, each header's text, bookmarks, REF fields and pictures, the body bookmarks, and for F-X331 A11 the body paragraph that holds each bookmark start |
| `fx320-word-comment-candidate-word.docx` | F-X320 A9c | The same against `fx320-word-comment-candidate.docx` (1189834a), and not authenticated beside the repair marker | The comment thread with replies, parent links and done flags, each range's text and anchors, the resolved state, and `matches_input` by content and thread position |
| `fx320-repair-offered.txt` | F-X320 A9c | Written inside the session window | That Word offered to repair the candidate and nothing was saved |
| `fx320-word-observation.txt` | F-X320 A9c | Written inside the session window, all three answers filled, and beside an authenticated docx | The user's three answers on what the comments pane shows |

Extra findings go to `EXTRAS.json` `problems` only, and each output carries `authenticated`. They never enter the F-X322 problems, `RESULT.json` or `DECISION.json`, and a missing extra is recorded as absent, not as a problem. The postflight writes `SESSION.json` and `DECISION.json` first, then runs the extras step inside a guard that turns any exception into a note, creates `word-16.115/extras` if it is missing, writes `EXTRAS.json` and adds its hash to `SESSION.json` (pass 3, S1). A docx output byte-identical to its input, or with a `dcterms:modified` outside the session, is refused as not saved by Word (pass 3, S2). The input fixtures already name Word or rdocx as their Application, so that field alone cannot authenticate a save.

### Final differential, S7

`DESIGN/compare.py` is the pre-registered comparison of the implemented build with Word 16.115. Both sides are `analyze.py` results of the same fixtures, rdocx's from the deterministic PDFs of each route (Native `to_pdf_deterministic`, Python and CLI). The compared pages are every page of `F322-CARLITO`, `F322-CALIBRI` and `F322-CARLITO-M12`, and the Arial, Cambria and Times New Roman pages of `F322-FACES`, whose bundled substitutes rdocx draws, 78 pages. A page passes when rdocx's `first` lies within `0.18 + abs(em - size) * first / size` of Word's. K1 uses the same tolerance and each saved-line label 0.5 pt. Validation on simulated Word (`DESIGN/validation/COMPARE-VALIDATION.json`):

| Simulated Word | rdocx today (`rdocx-8af7366b`) | Counterfactual R1 (`rdocx-cf-r1`) |
|---|---|---|
| R0, nearest grid | Pass, 78 of 78 | Fail, 26 pages |
| R1, nearest grid | Fail, 34 pages, label 3 -0.5112 | Pass, 78 of 78, K1 -0.1223, label 3 -0.0659 |

## Approach

Written for the expected outcome, D2 selecting one of R1 to R6. Under R0 only the evidence, the HLD text and the Carlito row of the test change.

1. **One metric owner.** `WordLineUnits` (`font.rs:1301`) gains the selected rule's split as a private value computed once per face in `WordLineUnits::of` (`:1314`) from fields it already reads. It is `None` where the rule gives R0.
2. **The carrier is the `FontId`.** `LoadedFont` (`:808`) gains a private `own_face: bool`, set in `resolve_font_inner` by the scope table above: true when the first lookup by the requested family found the face through embedded bytes or the database by that name, or through caller bytes (`caller_families` or a `caller_aliases` label) whose face's own family names (IDs 1, 16 or 21) include the requested name, checked with the existing `physical_requested_family_matches` (`:2568`) applied to the selected face. It is false for caller bytes under any other label, and when an explicit alias, the metric table or a generic fallback found the face (pass 2, S1). The ceiling reuse at `:3093`, which shares one `FontId` across request keys once 256 keys are cached, also matches `own_face`, so a substitute never reuses an own-face `FontId` or the reverse.
3. **`FontManager::word_line_metrics(font_id, size_pt)` (`:3235`) applies the split for an own-face `FontId`.** Its signature is unchanged. Every Word line consumer already calls it with the run's own `FontId`: `word_line_extent` (`crates/rdocx-layout/src/convert.rs:302`) for body, header, footer, cell, note and text box lines through `restore_word_line_heights` (`:169`), the paginator reflow (`crates/rdocx-layout/src/paginator.rs:5138`), detached measurement (`convert.rs:692`), the paragraph mark (`crates/rdocx-layout/src/engine.rs:14173`) and the atomic root caret (`engine.rs:14107`). One requested face and size therefore gets one baseline in every story.
4. **What moves and what does not.** Single, Multiple, at-least and gridded lines all take the split in `measure_word_line`, because only exact spacing skips it (`convert.rs:188` to `:191`). An at-least line keeps the height `natural.max(points)` (`:201`) and a gridded line whole grid rows (`:212` to `:218`), while the baseline moves with the split (D2 of pass 1). Exact spacing keeps the line breaker's metrics and does not move. The CJK and `USE_TYPO_METRICS` branches, `FontManager::metrics`, PowerPoint (which never calls `word_line_metrics`) and the PDF writer are unchanged.

The counterfactual `DESIGN/counterfactual-r1-own-face.diff` implements steps 1 to 3 for R1 in 122 diff lines of `font.rs`, with an environment switch `F322_CF_OFF` that restores today's split in the same binary, for attribution only. It produced every counterfactual number in this plan. It is evidence, not the implementation. It made every caller-bytes route own-face, which pass 2 narrowed (S1). No moved test uses caller bytes, so the seven attributions stand. The narrower rule keeps caller faces under a borrowed label on today's split, such as the Rust test at `crates/rdocx/src/document.rs:81279` and the Python test at `crates/rdocx-py/tests/test_rendering_threads.py:2030`, and the claim-time attribution confirms them.

No fitted constant, size table, font name, grid quantization or label offset is added.

### Public surface

No public type or signature changes. `TextSegment`, `GlyphRun` and the `FontManager` method set are unchanged, so F-X322 adds nothing to F-X321's source break inventory, and its order against the F-X321 claim does not matter for SemVer. The one public semantic change is that `FontManager::word_line_metrics` returns the selected split for a `FontId` whose request named its face, which changes deterministic Word layout for text requesting Carlito by name or through embedded or caller bytes. It is listed for F-X321's release notes as a rendering change. Python and WASM expose neither `TextSegment` nor `word_line_metrics` and gain nothing.

### Construction sites, S4

The split travels with the `FontId`, so no `TextSegment` construction site changes. Each site's disposition is the request that resolved its `FontId`:

| Site | `FontId` comes from | Split |
|---|---|---|
| `engine.rs:10719`, ordinary and multilingual run segments, and the multilingual base segment `:13742` | `resolve_font_for_text` with the run's effective family (`:13211`), or the per-slot family | The run's request |
| `engine.rs:12764`, `:12812`, list markers | The numbering level's marker family | The marker's own request |
| `engine.rs:13296`, `:13814`, note reference markers | `resolve_font_for_text` with the run's family | The run's request |
| `engine.rs:13447`, emphasis and annotation text | The run's `FontId` | The run's request |
| `engine.rs:13902`, `:13944`, `w:sym` symbols | The symbol's `w:font` family | The symbol font's request |
| `engine.rs:14066`, the empty caret | `resolve_font_for_metrics` with the caret family (`:14056`) | The caret's request |
| `engine.rs:14482`, structural field markers | The caller's `FontId` | The caller's request |
| `notes.rs:477`, the note separator marker | `resolve_font(Some("serif"))`, a generic fallback in deterministic mode | Windows split |
| `engine.rs:24218`, `:40139`, `paginator.rs:8586`, `:8587`, `:10023`, `:10154`, `:10406`, `:10450`, `math.rs:2971` | Test fixtures | Their own requests, listed below where they move |
| `oxml-layout` `font.rs` and `line.rs`, `oxml-pdf`, `rpptx-render` | Shared and PowerPoint callers that never call `word_line_metrics` | Unchanged |

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Word line split of an own-face request | `restore_word_line_heights` through `word_line_extent`, from the body producer, reflow, header and footer, table cell, note, text box and detached measurement. Native `Document::layout*`, `to_pdf*`, render, Python and CLI inherit it | `FontManager::word_line_metrics`, keyed by the `FontId` the run's request resolved | Fresh, cached, reflow around a floating object, save and reopen, a style edit from Calibri to Carlito |
| At-least and gridded lines | `measure_word_line` sets the ascent, then `natural.max(points)` or whole grid rows set the height | Same provider | Baseline moves, height kept (A14) |
| Exact spacing | `convert.rs:188` skips `measure_word_line` | Line breaker metrics | Unchanged (A10) |
| Substitutes and byte-free aliases | Same entry points | Windows split | Control (A8) |
| Embedded and caller bytes | `embedded_aliases`, `caller_families`, `caller_aliases` | The face's own tables | Embedded against requested Carlito equal. A LibreOffice round trip that drops the embedding falls back to the Windows split (A9, Q-F322-7) |
| Paragraph mark and empty lines | `engine.rs:14173`, `:14107`, empty-line carriers | The mark's own request | Blank paragraph, break-only line |
| Line number labels | `paginator.rs:3312` records `y + line.ascent` | Follows the body line | Saved-line source |
| Not affected | PowerPoint, `FontManager::metrics`, the PDF writer, CJK and typographic faces | | Existing tests |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `own_face` | `Carlito` requested on bundled Carlito, `Corpus Sans` resolved to embedded Carlito bytes, and Carlito caller bytes labelled `Carlito` are true. `Calibri`, `Helvetica`, `Segoe UI`, Carlito caller bytes labelled `Calibri`, an explicit alias `Foo` to `Carlito` and the note separator's `serif` are false | `font.rs:2946` to `:3104` | C2, C3, A8, A9 |
| `word_line_metrics(own Carlito, 24.0)` under R1 | Ascent 18.0, line gap 5.296875, descent 6.0, total 29.296875, against 22.8515625, 0 and 6.4453125 today. A face with `H < W` returns the Windows split | `DESIGN/font_inventory.jsonl` | C1, C4 |
| Mixed line | The greatest ascent and the greatest descent of the runs. Requested Carlito plus requested Calibri at 24 pt, 23.296875 above and 6.4453125 below, 29.7421875 under R1 (counterfactual `P_span` 29.742188) | `docs/hld/08-rendering-spec.md:729` | C5, D5 |
| At-least line | Requested Carlito 24 pt at-least 20 pt keeps height 29.296875 and moves its baseline +0.4453125. At-least 40 pt keeps 40 and moves the same | `convert.rs:201` | C9, A14 |
| Gridded line | Requested Carlito 24 pt on an 18 pt grid keeps two rows and moves its baseline +0.4453125 | `convert.rs:212` to `:218` | C9, A14 |
| Numeric scale | Design units times size over unitsPerEm in `f64`, no rounding, no grid | `font.rs:3235` | C1 |

## Dependency readiness

F-X290 is `in-progress` (`docs/sprints/BACKLOG.md:872`). Its body rule withdrawal is integrated at `41403565`, an ancestor of `8af7366b`, from `work/f-x290-claude` head `e362dc0b` with a `sprint-final-acceptance` handoff. Under Q-F322-4 the INT writes an F-X290 dependency-prefix checkpoint at F-X322's claim, and the transfer above removes the final-acceptance cycle. F-X322 relies only on the withdrawal: no body redistribution and no `allow_body_distribution` cache bit.

F-X321 is approved and unclaimed. F-X322 introduces no source break, so F-X321's break inventory and SemVer union are unaffected whichever lands first. The rendering change is listed for its release notes. If the INT prefers the `TextSegment` carrier after all (Q-F322-6), F-X322 must land before the F-X321 claim and the INT adds `oxml_layout::TextSegment` gaining a public field to F-X321's break inventory through a plan clarification.

The Word 16.115 session is the second readiness input, because the rule is selected by D2.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | The Word 16.115 session | `SESSION.json` with no problems and `DECISION.json` with `verdict.rule` set. Otherwise no implementation, and the fallback goes to the INT | Design | none | Session, pending |
| A2 | Calibri at 48 pt, deterministic | First baseline stays 45.703125 below the margin, within the test's 0.13 of 16.113's 45.80 (kept under Q-F322-1) and within the A5 tolerance (base 0.18) of 16.115's D1 `first`. The Arial, Times New Roman, Cambria and Courier New rows and their substitute rows keep their bits | Body producer | `a_first_line_puts_its_baseline_where_word_draws_it` | D1 |
| A3 | The K1 source built in code | rdocx first baseline within the A5 tolerance of the Word 16.115 K1 baseline (82.677734375 under R1 to R6) | Body producer | `an_eleven_point_carlito_first_line_sits_on_word_16_115s_baseline` | D7 |
| A4 | The saved-line source built in code | Each label lower edge within 0.5 of Word 16.115, every label on its body baseline, body and label order unchanged | Body producer, labels | `saved_line_number_labels_sit_on_word_16_115_body_baselines` | D6 |
| A5 | Requested Carlito at every fixture size, `line` 240, stack and wrapping paragraph | rdocx `first` within `0.18 + abs(em - size) * A / size` of Word 16.115's `first` | Body producer | `a_carlito_first_line_follows_its_own_word_split_at_every_size` | D2 pages, final differential |
| A6 | Every bundled face alone on a line at 10.5, 11 and 12 pt and `line` 240, 264 and 360 | Height unchanged, all 45 cells | All stories | `a_single_line_takes_the_word_pitch_of_every_bundled_face_and_its_microsoft_name`, unchanged | D3 |
| A7 | Requested Carlito and requested Calibri on one line | Greatest ascent plus greatest descent | Body producer | `a_mixed_carlito_and_calibri_line_takes_each_sides_greatest_word_extent` | D5 |
| A8 | Calibri, Helvetica and Segoe UI requests, a byte-free alias to Carlito, Carlito caller bytes labelled `Calibri`, a run with no font | Today's split, bit for bit | All stories | `a_substituted_face_keeps_the_windows_split` | none |
| A9 | Carlito bytes embedded as `Corpus Sans`, and Carlito caller bytes labelled `Carlito` | The face's own split, equal to requested Carlito. In `public_authored_theme_and_fonts_match_pinned_word_resolution` the embedded-against-Carlito assertion is unchanged, the LibreOffice round trip is compared with the same text requested as an absent family, and the test asserts that the round trip lost `word/fonts/font1.odttf`, `w:embedRegular` and the `w:altName` "Carlito" (Q-F322-7) | All stories | `an_embedded_face_takes_its_own_word_split` | none |
| A10 | Exact spacing, CJK and `USE_TYPO_METRICS` faces, PowerPoint text | Unchanged | Named paths | existing tests | none |
| A11 | A held layout, a style edit from Calibri to Carlito, save and reopen | Held result unchanged, fresh and reopened equal and moved | Native lifecycle | `restyling_to_carlito_moves_fresh_and_reopened_baselines_only` | none |
| A12 | The hash harness | 49 entries and 7 golden buffers unchanged | Samples | none | `hash_harness.py --check`, `golden_png_harness.py --check` |
| A13 | The diff | No numeric literal other than font table fields and existing scaling | Review | microscope | none |
| A14 | Requested Carlito at-least below and above its natural height, and on a line grid | Height kept, baseline moved by the split | Body producer | `at_least_and_gridded_carlito_lines_keep_height_and_move_baseline` | none |
| A15 | One Carlito 11 pt request in body, header, footer, cell, footnote and text box | One baseline offset in every story | All producers | `one_carlito_request_has_one_baseline_in_every_story` | none |
| A16 | The resolution cache at its 256-key ceiling | A substitute and an own-face request of one face keep distinct splits | `FontManager` | `the_resolution_ceiling_never_shares_an_own_face_split_with_a_substitute` | none |

The two transferred residuals map to A3 and A4, the 48 pt constraint to A2, "several sizes" to A5.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Synthetic faces from `synthetic_word_metric_font` (`font.rs:6558`), extended to take arbitrary `hhea`, Windows and typo values (N2), with the Carlito, Candara, Calisto MT Bold, Goudy Old Style Italic, Mistral and Consolas tables | Exactly the selected rule's A | Each unselected rule as a mutant |
| C2 | Requested Carlito against requested Calibri on bundled Carlito | Different baselines, equal pitch | S-phys moves Calibri, R0 leaves Carlito |
| C3 | Helvetica fallback, Segoe UI to Selawik, byte-free alias, Carlito caller bytes labelled `Calibri`, embedded `Corpus Sans`, Carlito caller bytes labelled `Carlito` | Windows split for the first four, own split for the last two | A name-table match only, which leaves embedded bytes on the Windows split, and a label match only, which moves the `Calibri`-labelled caller face |
| C4 | Single face, `line` 240, 259, 278, 360 | Height bits unchanged, extra space below | An ascent-only change adding 38 units |
| C5 | Mixed requested Carlito and Calibri | Max ascent plus max descent | Taking the first run's split |
| C6 | Body, header, footer, cell, note, text box | One offset | A body-only rule like F-X290's |
| C7 | Blank Carlito paragraph, break-only line | Mark split follows the mark request | Mark path left on R0 |
| C8 | Held, fresh, edited, reopened | Held stays, others move together | A stale cache across a request change |
| C9 | At-least below and above natural, gridded | Height kept, baseline moved | Treating at-least or grid like exact |
| C10 | 257 request keys reaching one face both ways | Splits stay per request | Ceiling reuse ignoring `own_face` |

Compatibility mode is a session check (`F322-CARLITO-M12`), not a code branch. Bold and italic Carlito share the regular tables.

## Rejected alternatives

- A public `TextSegment` field (revision 1). The per-item request already exists privately as `WordMultilingualStyle.requested_family` (`engine.rs:72` to `:83`), but it does not survive line breaking, and the reflow and detached measurement call `restore_word_line_heights` without it (pass 1 ruling). The `FontId` already exists per request key and reaches every consumer, so the flag belongs there, with no source break and no per-site change.
- A second `FontId` per request. Unnecessary, because `resolve_font_inner` already allocates one per key. A new allocation scheme would change PDF font resources.
- Reapplying the F-X290 body rule. Body-only and physical-face based, both properties broke tests.
- S-phys. It moves Calibri 48 pt text 0.79 pt from Word.
- A Calibri metric table inside rdocx. A constant table of another vendor's font, where the substitute's own Windows fields give the same answer.
- Fitting a size-dependent offset. Forbidden by the backlog and contradicted by the 48 pt point.
- Rounding to Word's 0.24 pt paint grid. Word's heights are unrounded (PR 225), and the F-X290 plan rejected a grid.
- A seventh session fixture with Carlito embedded under another name. The INT ruled the embedded behavior, and the F-X322 decision stays at six files.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | `a_first_line_puts_its_baseline_where_word_draws_it`, the Carlito row set to the 16.115 Carlito 48 pt `first`, the four other substitute rows annotated as copies of their Microsoft rows | Calibri row unchanged, Carlito row RED on Base, GREEN after |
| local scoped | regression | `an_eleven_point_carlito_first_line_sits_on_word_16_115s_baseline` | K1 source as raw XML in code, RED then GREEN |
| local scoped | regression | `saved_line_number_labels_sit_on_word_16_115_body_baselines` | Saved-line source as raw XML in code (Arial document defaults, bold Normal, italic 16 pt `LineNumber`, mode 12), RED then GREEN |
| local scoped | regression | `a_carlito_first_line_follows_its_own_word_split_at_every_size` | 16.115 `first` values, RED then GREEN |
| local scoped | regression | `a_mixed_carlito_and_calibri_line_takes_each_sides_greatest_word_extent` | RED then GREEN |
| local scoped | regression | `a_substituted_face_keeps_the_windows_split` | GREEN on both, a control |
| local scoped | regression | `an_embedded_face_takes_its_own_word_split` | RED then GREEN |
| local scoped | regression | `public_authored_theme_and_fonts_match_pinned_word_resolution`, the round-trip assertion restated | The round trip has no `word/fonts/font1.odttf`, no `w:embedRegular` and no `w:altName` "Carlito", and renders like the same text requested as an absent family. RED on Base for the new oracle, GREEN after |
| local scoped | regression | `at_least_and_gridded_carlito_lines_keep_height_and_move_baseline` | RED then GREEN |
| local scoped | regression | `one_carlito_request_has_one_baseline_in_every_story` | RED then GREEN |
| local scoped | regression | `restyling_to_carlito_moves_fresh_and_reopened_baselines_only` | RED then GREEN |
| local scoped | unit | `word_line_metrics_selects_the_measured_split_for_an_own_face_request` and `the_resolution_ceiling_never_shares_an_own_face_split_with_a_substitute` in `font.rs` | C1, C10 |
| local scoped | mutants | M1 S-phys, M2 always R0, M3 to M7 the five unselected rules, M8 body-only scope, M9 mark path on R0, M10 ceiling reuse ignoring `own_face`, M11 embedded bytes treated as substitutes | Each RED on at least one named test |
| final sprint | differential | `compare.py` of the Native, Python and CLI deterministic PDFs of the six fixtures against `word-16.115/RESULT.json` | `ok` true for every route |
| final sprint | harness | `hash_harness.py --check`, `golden_png_harness.py --check` | Unchanged |

Test gate: differential, the `compare.py` row. New tests go into the existing `word_line_height_regressions` module of `regression_test.rs` or the existing unit modules, so no test binary is added.

### Expected test pin changes, S3

`DESIGN/carlito_inventory.py` scans every Rust file under `crates` and every Python test for Carlito, attributes each occurrence to its enclosing function, and follows test-code helpers through their plain calls in the same file to every `#[test]` that reaches them. Production code that names Carlito, such as the substitution table, is listed and not followed. `DESIGN/CARLITO_TEST_INVENTORY.json` (sha256 1062b935) holds 275 candidate Rust tests, 31 production references and 60 Python occurrences.

The counterfactual run decides which candidates move. One binary set (`cargo test -p oxml-layout -p rdocx-layout -p rdocx -p rdocx-cli --no-fail-fast`) ran with the rule on and with `F322_CF_OFF=1`, 5117 test outcomes each. `DESIGN/attribute.py` writes `DESIGN/counterfactual/ATTRIBUTION.json` (sha256 9a5db087), with both logs beside it. The one long debug-build performance test `document::tests::body_lookup_work_is_linear_at_250_and_1000` was stopped in both runs after every other rdocx lib test had passed, and is not attributed. Exactly seven tests move, all in the inventory:

| Test | Binary | Rule on | Disposition |
|---|---|---|---|
| `font::tests::word_line_metrics_are_the_windows_extent_and_its_external_leading` | `oxml-layout` lib | Carlito row 1950/550/0 becomes 1536/512/452 | Expected. Its requested-Carlito row takes the own split, and a substitute row is added for the Windows split |
| `word_line_height_regressions::a_first_line_puts_its_baseline_where_word_draws_it` | `regression_test` | `Carlito: baseline 46.59375 against Word's 45.8` | Expected. Q-F322-1 replaces the copied row with the 16.115 Carlito value |
| `f266a_mixed_script_typography::mixed_script_page_matches_the_pinned_geometry_and_reading_order` | `integration_test` | Digest `9843dd6e` against `76a56930` | Expected, a requested Carlito 11 pt Latin run. Re-recorded in the labelled behavior commit |
| `f266b_ruby_and_emphasis_typography::ruby_and_emphasis_page_matches_the_pinned_geometry_and_reading_order` | `integration_test` | Digest `7ef39870` against `c2d4266e` | Expected, the same. Re-recorded |
| `f266c_character_grid_and_vertical_text::grid_and_vertical_page_matches_the_pinned_geometry_and_reading_order` | `integration_test` | Digest `78fd2eba` against `2002409b` | Expected, a gridded Carlito line (D2 of pass 1). Re-recorded |
| `dense_form_matches_reviewed_one_page_geometry` | `regression_test` | Digest `9244679099358137450` against `5302818789495566545` | Expected, Carlito 9 pt document defaults in body and cells. Re-recorded. Self-recorded in deterministic mode, not a Word measurement |
| `theme_and_embedded_font_tests::public_authored_theme_and_fonts_match_pinned_word_resolution` | `integration_test` | The first PNG assertion (`:2380`, embedded `Corpus Sans` against requested `Carlito`) passes. The second (`:2412`) fails | Restated under Q-F322-7: round trip against an absent-family request, with the lost embedding and altName asserted |

The embedded-font test holds two assertions. The first, the one pass 1 named, passes under the rule: embedded Carlito bytes and a Carlito request both take the own split. The second compares the authored document with its LibreOffice 26.2.5.2 round trip. The kept round trip (`DESIGN/counterfactual`, from the failed run's temporary folder) shows LibreOffice dropping both the embedded `font1.odttf` and the `w:altName` "Carlito", so the reopened `Corpus Sans` is no longer embedded and resolves through the generic fallback to Carlito as a substitute, with the Windows split. Under the INT's D3 ruling the two documents now name different faces, so the second assertion cannot hold unchanged. Under Q-F322-7, as the INT ruled on pass 2, the round trip is compared with the same text requested as an absent family, and the test asserts the two losses so it fails if LibreOffice starts keeping the embedding.

One test fails in both runs and is not attributed: `public_authoring_conformance_harness::sanitized_public_authoring_fixture_passes_every_conformance_stage`, because `git ls-files` has no repository in an export. Candidates the inventory lists but that do not move include `a_vertical_run_rotates_inside_its_line_and_compresses_on_request` and `empty_paragraph_uses_resolved_default_metrics`. The Python suites and PowerPoint did not run. PowerPoint never calls `word_line_metrics` (only `oxml-layout`, `rdocx-layout`, `rdocx` and the regression test do), and the 60 Python occurrences stay pending for the final union, attributed the same way at the claim.

## HLD impact

- `docs/hld/08-rendering-spec.md`: the Word line metric paragraph and the body metrics paragraph state the selected split and its scope, and record Stencil's 1.0 em pitch (PR 225) as a known exception outside F-X322.
- `docs/hld/12-testing-strategy.md`: the Word render fidelity gate and the body controls name the Word 16.115 session, the copied substitute rows and the Carlito row.

Under R0, the same two files, without the split.

## Risk routing

- **Layout, line breaking, text shaping**: deterministic font mode for every baseline, deliberate re-record only. The hash and golden harness run at the final gate.
- **External oracle comparison**: Word 16.115 (26110837) and Poppler 26.01.0 pinned and recorded by the preflight. The final differential row.
- **Compatibility, numeric conversion**: the rule is selected from measured Word output by pre-registered checks D1 to D7, simulated before the session.
- **Shared semantic behavior with multiple consumers**: A15 compares one request across six producers.
- **Cached read facts**: A11 and A16. The `FontId` per request key keeps cached paragraph layouts apart.
- **Public API of a published crate**: no signature change. The `word_line_metrics` rendering change is listed for F-X321's release notes.

## Hash harness

Expected unchanged: 49 entries and 7 golden buffers. The counterfactual build ran both harnesses with the rule on and with it off. Both report `hash_harness: 49 entries match` and `golden_png_harness: 7 page-one pixel buffers match at 150 DPI` with pdftoppm 26.01.0 (`DESIGN/counterfactual/hash-on.log`, `golden-on.log`, `hash-off.log`, `golden-off.log`). The samples request Calibri (the default), Arial, Courier New, Georgia, Helvetica and Times New Roman, never Carlito or Selawik, so every sample run is a substitute and keeps the Windows split. Under R0 nothing changes. Any harness delta at implementation is undeclared and blocks.

## Implementation checklist

- [ ] Run the Word 16.115 session, record the `SESSION.json` and `DECISION.json` hashes, and revise this plan to the selected rule.
- [ ] The INT writes the F-X290 dependency-prefix checkpoint and applies the ownership transfer wording.
- [ ] Confirm the counterfactual pin list on the claim Base for the selected rule and the S1 caller rule, including the Python suites, before the behavior commit.
- [ ] Record the optional extras in `word-16.115/extras/EXTRAS.json` for F-X327 A7 and F-X329 A11, whatever the F-X322 verdict.
- [ ] Implement Approach steps 1 to 3. RED on Base, GREEN on the fix, mutants M1 to M11.
- [ ] Update exactly the HLD files above.
- [ ] Independent microscope with zero findings.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F322-1 | F-X322 A2, A5 | Replace `("Carlito", 45.80)` with the 16.115 Carlito 48 pt first baseline | Answered by the INT on pass 1: replace it with the 16.115 first baseline per D1, keep the Calibri row and its 0.13 tolerance, annotate the Liberation Sans, Liberation Serif, Caladea and Liberation Mono rows as copies. The INT records that the "five Calibri and Carlito points" of the Q-S961-INT-31 withdrawal included one copied row |
| Q-F322-2 | F-X322 A2, D1, D2 | Stop rather than widen a tolerance | Answered: stop at an INT question, with the D1 fix and the S5 fallback report |
| Q-F322-3 | F-X322, F-X321 | Carrier for the request | Answered with conditions: a `TextSegment` field, only if D2 selects one of R1 to R6, defined for embedded faces and aliases, with minimal or hidden `FontManager` additions and carried through F-X321. Revision 2 proposes a smaller carrier, see Q-F322-6 |
| Q-F322-4 | F-X290 A4, F-X322 A3, A4 | Dependency and ownership | Answered: an F-X290 dependency-prefix checkpoint at claim, and the K1 residual and A4's label 3 obligation transfer to F-X322 explicitly, wording above |
| Q-F322-5 | F-X322 | Stencil | Answered: outside D2 and every A-ID, still measured, recorded in HLD 08 as a known exception |
| Q-F322-6 | F-X322, F-X321 | Revision 2 carries the request as a private `own_face` flag on the `FontId` that `resolve_font_inner` already allocates per request key, instead of a public `TextSegment` field | Answered by the INT on pass 2: confirmed, conditional on S1 (caller bytes own-face only under one of the face's own family names), with A16 and C10 kept for the ceiling reuse |
| Q-F322-7 | F-X322 A9 | `public_authored_theme_and_fonts_match_pinned_word_resolution` asserts that the LibreOffice round trip renders like the authored document. LibreOffice drops the embedded font and its `w:altName`, so under the D3 ruling the round trip is a substitute and the authored document is not. Recommend restating that assertion as the round trip against the same text requested as an absent family (the generic fallback), keeping the embedded-against-Carlito assertion as it is | Answered by the INT on pass 2: accepted. Compare the round trip with an absent-family request, keep the embedded-against-Carlito assertion, and assert in the test that LibreOffice drops the embedding and the altName. The alternative is rejected, because a reopened document names no last embedded face |

## INT approval, 2026-11-13

The claude INT approves revision 4 (sha256 11e12617) after design contract passes 1 to 4, the last with 0 defects, 0 smells and 3 nitpicks (`.claude/reviews/F-X322-design-contract-pass-4.md`). The Q-F322-4 ownership transfer wording is applied at approval to the F-X290 and F-X322 backlog entries and to the F-X290 plan. The F-X290 dependency-prefix checkpoint is written at claim. The session package in temp custody `s961-f322-design-1` (SESSION_PINS.json 7e26114a, MANIFEST.sha256 3dd35e8b) is handed to the user with the two wording nitpicks folded into the handed steps: the PDF instruction covers items 1 to 6 only, and item 9 selects by shift-clicking at the start of `after`. The third nitpick, `dcterms:modified` written to the minute, stays a known non-gating edge for the optional extras. Implementation waits for the Word 16.115 measurements.

## INT clarification, F-X320 step 10, 2026-11-14

Recorded by the claude INT at the F-X320 approval (`.claude/plans/F-X320-design.md`, INT approval). Item 10 and its three outputs are added to the optional extras, and item 9 records the F-X331 A11 fact. `extras.py` is now sha256 639dcdaa and `session.py` 7e97b012, which counts the extras from `extras.OUTPUTS`. `SESSION_PINS.json` is 9a7a9427 and `MANIFEST.sha256` d93a1cc5. The earlier pins are kept in the package under `rev4/` and `rev5/`. The F-X322 fixtures, analysis and decision are unchanged, and none of the extras gates F-X322.

## Installed Word capture and Q-F322-2 ruling, 2026-12-12

The sprint owner approved qualifying R6 on the installed Microsoft Word
16.115.3 build 16.115.26112915 and accepted both saved-line controls below.
This ruling updates A1, the Word build for A2 through A5 and the input for
A4. The historical build pin, the failed decision and its tolerances remain
recorded above. The accepted evidence bundle is
`.claude/scratch/S96.2-F-X322-Word-16.115.3`. Its `SHA256SUMS` digest is
`28dee8578102df76bea687287d7a71cbc3b757b7a59db198a4d2bac6578b8c46`.

Word exported five hash-matched original DOCX inputs with Save As, PDF and
Best for printing on macOS 27.2.1 build 26B131. The 119 pages include four
fixture families and K1. The historical measurement programs, identified
by the recovered SESSION_PINS.json, used Poppler 26.01.0 and the actual
installed font inventory. All 80 decisive pages have identified faces.
Calibri at 48 pt passed D1 at 45.60 pt. Carlito at 48 pt measured 46.56 pt.
A5 uses every Carlito size and the original em-adjusted tolerances.

The primary decision selected no rule. D3 failed on 16 stack rows, D4
failed for Candara at 24 pt and D5 failed on all four mixed rows under
the prescribed R0 probe. Four report-only Stencil pages paint uppercase
HXGP. The original analyzer searches for mixed-case Hxgp. The complete
measurements, including those four pages, are retained. The primary
decision SHA256 is
`3ff0b739d0c679e0daf425cbfb26a63ed713d5343d10c56997b3e1fb7c429ac1`.
The original all-face result is evidence of the scope of the fallback.

A1 now accepts this capture and the owner's express selection of the
preregistered R6 fallback. R6 computes the hhea ascender plus its line gap
only on the eligible own-face Windows branch when the hhea total equals
the Windows total. Every other request follows the existing ownership,
substitution and metric rules above. No font-name special case or agreement
on other physical fonts is inferred. Qualify the synthetic equality
boundary, mixed-line maximum ascent and descent, and all A2 through A16
checks with unchanged tolerances. The 11 original mutants, 49 hash entries
and seven golden page buffers remain required.

K1 measured 82.80 pt at 11.04 pt em. R0 missed by 0.32637 pt.
The R6 prediction is 82.677734375 pt. For A4, use the exact predecessor
DOCX with SHA256
`8225a58c1dcde64e6c0a5ea8eca7ef3e37a65e402fd893828fbef55874428a64`
and its Word 16.115.3 Save As copy with SHA256
`4a8de1b8cb33ba27f5cc026aede7eed4845c1337565e1700676f602ddca5dcc5`.
The original historical saved ZIP with digest beginning 49931a43 remains
missing. Its recovered main XML and the new main XML differ only in
paragraph identifiers and revision identifiers. Both controls independently
gave body baselines 59.28, 101.28 and 143.04 pt and label lower edges
62.68896, 104.68896 and 146.44896 pt for labels 2, 3 and 4. Compare the product's Word-saved source against both independent Word
measurements at the unchanged 0.5 pt bound, alongside the in-code A4 case.
The diagnostic measurements have SHA256
`a0a3eef2813dc8214c7f3aea20036521be0dfc2a82cfa5745b43b33cf54b42cc`.

The integrated F-X290 withdrawal at 414035651db0184765b710978c0334317ffd4c72
is an ancestor of the current sprint base 8693b2b57. The shared backlog
lists F-X290 as done. Its transferred A3 and A4 obligations belong to
F-X322. This records the dependency checkpoint for claim.

### S7 route and document identity for the two accepted controls

On each of the three actual producers, Native, installed Python and CLI,
export the four generated fixture packages, K1 and both D6 packages.
Before each export verify the DOCX digest by its role. For the four
generated fixtures and K1 use the existing deterministic profile. For D6
use the original caller-supplied Carlito regular and Arial bold italic file
digests from F-X290, respectively b4ff23ba and 399f00fe, with bundled
fallback. Use each producer's actual public font-input entry point.

Run the recovered measure_pdf.py on every actual output with Poppler
26.01.0. Keep the source role, route, source digest and resulting PDF
digest with each result. Read D6 shows by role and exact PDF digest.
Require one page, all three BODY_MARK texts in order, one each of labels
2, 3 and 4 in order, the labels on their corresponding body baselines,
and a real Poppler lower edge for each. Keep predecessor and saved results
separate. File names are display labels and never choose a D6 role.

Use the existing analyze.py and compare.py logic on the 78 specified
pages and K1. Require exactly the original 78 distinct page keys and a
passing K1. For each accepted Word PDF in turn, populate a fresh
`word.retained.saved_line.labels` from its three measured labels. Populate
a fresh `rdocx.retained.saved_line.labels` from that producer's actual
output for the Word-saved DOCX. Invoke the unchanged compare function
twice per producer. Require both independent `ok` values, 78 passing
pages and three passing labels in each. A missing, duplicated, unjoined
or swapped control is a failure. This keeps the 0.5 pt saved-label gate
and both physical Word observations without merging results by filename.

The predecessor omits paragraph spacing defaults. F-X290 already measured
the resulting direct-input pitch difference. R6 is a baseline split and
preserves the pitch. On the integrated pre-change Native library the
direct-input body baselines are 58.851562, 88.14844 and 117.44531 pt,
whereas the saved input gives 58.851562, 100.78711 and 142.72266 pt.
Record both direct routes on every producer. On the predecessor require
the same line pitch as before within 0.001 pt and the same R6 shift of
each body baseline and each label lower edge, 38 * 24 / 2048 pt within
0.001 pt. Report all three absolute differences to its Word export.
The saved-source product comparison above owns A4 and enforces its three
absolute edge bounds against both Word controls. The predecessor's omitted
defaults do not become part of F-X322's spacing implementation.

The pre-change Native library failed 36 of the 78 prescribed pages on
this installed Word comparison. The four mixed Word pages all agree with
the R6 prediction for both first baseline and pitch. Their first values
are 23.28 and 46.56 pt. Their measured pitches are 29.747368 and 59.493333
pt against 29.7421875 and 59.484375 pt. This separate R6 check preserves
the original D5 failure on its R0 probe.

### Signed extents and an omitted family, 2026-12-12

R6 redistributes a fixed line height. Apply its equality result only when
the resulting above-baseline extent (hhea ascender plus signed line gap)
and the resulting below-baseline extent (negated hhea descender, as in the
existing producer) are both at least zero. Keep the original Windows split
when either final extent is negative. The existing Word line builder takes
nonnegative maxima separately. Feeding it a negative extent changes
pitch. The public producer continues to accept the same font bytes.

The three-paragraph Native render of checksum-correct caller fonts
exercised this boundary with the real Word line builder. Windows
(850, 350) and hhea (1000, -300, -100) have realizable extents. The
signed gap moves the first baseline from 81.96094 to 82.546875 pt and
preserves the 14.0625 pt pitch. Windows (900, 300) and hhea
(500, 100, 800) gave a negative descent. Windows (950, 400) and hhea
(500, -1500, -650) gave a negative ascent. Unconditional R6 increased
the respective pitches from 14.0625 to 15.234375 pt and from 15.820315
to 17.578125 pt. Require the old pitch and Windows split on those two
controls, and the R6 baseline and old pitch on the first control.
The input DOCX has SHA256
`3dda9225531c7e2a9b0fd0942e52bb130a57082c7c9a1362fcac78104cc72950`.
This feasibility check preserves the signed-gap case and the A6 pitch
contract. It changes none of the 80 measured Word decision pages.

For A8 preserve the distinction between an omitted family and an explicit
Arial request through the resolution cache. With document-embedded Carlito
registered as Arial, the explicit request qualifies for the embedded
face's split. The omitted request keeps the Windows split. Exercise both
request orders and ceiling reuse. Preserve existing explicit-family aliases
and caller-byte rules. No public API change is needed for either boundary.

## Hosted oracle fixture correction

S96.2 run `49523837537`, Rust 1.93 job `152470860451`, reached the pinned
LibreOffice 26.2.5.2 round trip and retained `word/fonts/font1.odttf` on
Linux. The same test with the same LibreOffice version passed the original
absence assertions on macOS. Q-F322-7's observed macOS export behavior is
therefore platform-specific. For the A9 absent-family row, remove the embedded
regular face and the alternate name from the authored input and disable font
embedding before converting it. Require the package and direct font-table
assertions after conversion and compare its deterministic PNG with the explicit
absent-family reference. Keep the embedded input comparison against a Carlito
request and require the two
reference images to differ. This preserves the renderer acceptance criteria
without making the absent-family fixture depend on exporter font retention.
