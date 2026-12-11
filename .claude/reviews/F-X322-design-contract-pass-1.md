# F-X322 design contract pass 1

Independent design contract review of `F-X322-design.md` (sha256 1e28019d94133401e73e107a7eb7625932b25f291d8f5b0062a3154d665d54aa, draft revision 1) for sprint S96.1, written 2026-11-13. No tracked file was edited, nothing was committed, Word was not launched and no PDF was created. Nothing was built, because every claim checked here could be settled from the custody outputs, the font tables and the source.

Classification: D is a defect that must be fixed before approval. S is a smell that should be fixed or explicitly accepted by the INT. N is a nitpick.

## What was checked and how

- All 37 MANIFEST entries verify (`shasum -a 256 -c MANIFEST.sha256`). The draft hash matches.
- The canonical head is now `5aaed9f2`. `git diff 953fd5ba..HEAD` touches none of the cited source, test or HLD files, so every line citation still holds.
- `python3 -I session.py preflight` was read line by line first. It writes `word-16.115/PREFLIGHT.json` into its own folder, so it was run on an rsync copy in the reviewer scratchpad, not in the custody folder. It exited 0 with no problems: Word 16.115 (16.115.26110837, plist sha256 34e77823), Poppler 26.01.0, all six fixture hashes and all fifteen face file hashes as expected. The custody folder was not touched.
- `predictions.py` rerun on the copy reproduces `PREDICTIONS.json` byte for byte (sha256 4225f12a). `analyze.py` rerun on `rdocx-953fd5ba/shows.jsonl` reproduces `RESULT.json` except for the `shows` path field.
- Font tables were read with an independent stdlib sfnt reader (fontTools is not installed), run with `-I`, not with the drafter's `font_metrics.py`.
- The Word history was read from `history-16.114.4/shows.jsonl`, and the 48 pt provenance from PR 225 (`gh pr view 225`) and the blame of `regression_test.rs:46565` to `af09d052` (F-X146).
- The decision procedure was stress tested by a simulation (scratchpad `tools/sim.py`, `sim2.py`, `sim3.py`) that feeds `analyze.py`'s own fit and tolerance with Word-like coordinates quantized to the 0.24 pt grid the retained 16.114.4 PDFs show.

## Confirmed facts

- Calibri from the Word DFonts (sha256 ea801e1f): `hhea` 1950, -550, 0, OS/2 Windows 1950, 550, typo 1536, -512, 452. Calibri Bold and Italic are the same.
- Carlito Regular, Bold, Italic and BoldItalic in `crates/oxml-layout/fonts/`, the installed copy (sha256 b4ff23ba) and the Apple `Carlito.ttc` all have `hhea` 1536, -512, 452, Windows 1950, 550, typo 1536, -512, 452.
- The discriminating faces give exactly the R0 to R5 values in the draft table (Constantia 1950 and 1990, Candara 1936 and 1950, Calisto MT Bold 1954 and 1766, Goudy Old Style Italic 2060 and 1972, Consolas 1884 and 1871, Mistral 1848, 1990 and 1543, Wide Latin 1975, 2089 and 1616, Baskerville Old Face 1805, 1824 and 1536). Aptos sets `USE_TYPO_METRICS`. Every planned face has fsType 0x0008, so Quartz will embed it, as it did Calibri in 16.114.4.
- Among the bundled Windows-branch faces only Carlito (all four styles) and Selawik separate the rules, as the draft says.
- The key claim holds. PR 225's measurement table lists only "First baseline, Calibri 48" (45.80) and "First baseline, Arial 48" (45.05). Every substitute row of `a_first_line_puts_its_baseline_where_word_draws_it` copies its Microsoft row, so `("Carlito", 45.80)` is not a Carlito measurement. Calibri's `hhea` split equals its Windows split, so the 48 pt point cannot falsify an `hhea` split on real Calibri.
- The residuals reproduce from the custody outputs: K1 82.4736328125 against 82.80, bodies 58.8515625, 100.787109375 and 142.72265625, labels 62.242187, 104.177735 and 146.113285 against 62.68896, 104.68896 and 146.44896 (label 3 at -0.511225). The R1 to R5 predictions (-0.1223, +0.0169, -0.0476, +0.1280, -0.0015, -0.0659, +0.1096) are correct.
- The hash harness claim holds: `generate_all_samples.rs` requests Arial, Courier New, Georgia, Helvetica and Times New Roman plus the Calibri default, never Carlito or Selawik.
- In the retained Word PDFs `pdfinfo` reports no Creator and the Producer `macOS Version 26.6.2 (Build 25G83) Quartz PDFContext`, so the producer check will not falsely refuse.

## Findings

### D1. The D2 estimator can refuse every rule when one rule is exactly right

`analyze.py:86-92` fits the distinct baselines of a page by least squares and D2 (`analyze.py:134-141`, `session.py:163-165`) compares the intercept `A_fit` with each rule at a flat 0.13 pt. Word 16.114.4 paints every retained baseline on a 0.24 pt grid (82.80, 59.28, 101.28 and 143.04 are 345, 247, 422 and 596 steps) and rounds the em (11 pt paints at 11.04). Rounding errors on a stack are correlated when the pitch is close to a whole number of grid steps, and the least-squares intercept then carries more than the half step.

Concrete case, F322-FACES page 38, Arial 48 pt, ten lines, where every rule gives 1921 units. The pitch is 229.98 grid steps. With nearest rounding the first baseline is off by +0.097, the fitted slope drifts to 55.165 against 55.195 and the fitted intercept is off by +0.158. Arial is a control, so its page fails every rule, and D2 selects nothing whatever Word's rule is. The simulation shows the same for every truth rule R0 to R5, under nearest, floor and ceiling rounding, with and without em rounding. Goudy Old Style Italic 24 pt fails at 0.131 as well.

Taking the first baseline instead (`first`, already computed at `analyze.py:92`) bounds the error by the half step. With the first baseline and the A5 tolerance `0.13 + abs(em - size) * A_rule / size` the simulation selects exactly the true rule for each of R0 to R5, both when Word lays the line out at the rounded em and when it lays it out at the nominal size and paints at the rounded em. With a flat 0.13 the second model again selects nothing.

Fix: make D1, D2 and D4 compare `first`, use the A5 tolerance in D2 and D4, keep `A_fit` and `P_fit` as reported diagnostics, and make A5 and the revised Carlito row of Q-F322-1 pin the first baseline. Rerun the dry run afterwards. The session cannot be rerun cheaply, so this must be right before the user runs it.

### D2. A10 says at-least spacing and grid lines are unchanged, but both move

Approach step 4 (draft line 184) and A10 (line 224) say exact and at-least spacing and a line grid are unchanged. In `convert.rs:188-191` only `LineSpacing::Exact` skips `measure_word_line`. An at-least line and a gridded line both reach `word_line_extent` (`convert.rs:302-332`), so `line.ascent` takes the new split and the baseline moves by 38 units for a Carlito request. Only the height is kept, by `natural.max(points)` and by whole grid rows. The draft's own pin list then expects the F-266c grid digest (`integration_test.rs:23410`, `grid_and_vertical_document`, Carlito) to move, which contradicts A10.

Fix: restate A10 as exact spacing only. Add at-least and grid rows to the consumer map with the expected baseline move and unchanged height, and add a discriminating test (an at-least Carlito line whose value is below and above the natural height, and a gridded Carlito line). If the INT wants them unchanged, that is a new product choice with its own code path, and the plan must say so.

### D3. S-req by name mislabels a document-embedded face, and breaks a pinned test that is not listed

`physical_request` is true only when the requested family matches name IDs 1, 16 or 21 of the selected face (draft line 202, `font.rs:2568-2585`). A document that embeds the Carlito bytes under its own family name is therefore treated as a substitute and keeps R0. Word lays text out with the embedded bytes themselves, so under the rule the session is expected to select, Word would put that text at 1988 units, not 1950. The plan is silent on embedded fonts, and C3 (line 237) names "a match on the alias target" as a wrong implementation.

The pinned test `public_authored_theme_and_fonts_match_pinned_word_resolution` (`integration_test.rs:2296-2381`) embeds Carlito as "Corpus Sans" (`corpus_font` and `embedded_font`, `:1919-1932`) and asserts that the authored page renders to the same PNG as the same text requested as "Carlito". Under the draft rule the two baselines differ by 38 units at 18 pt, 0.33 pt or about 0.7 px at 150 dpi, so the assertion fails. The test is not in the expected pin list (line 274).

Fix: state the scope for document-embedded faces and for caller aliases separately. The Word-consistent choice is that an embedded face takes the rule on its own tables, which also keeps this test unchanged. Either way, add the embedded case to the consumer map, the behavior contracts and C3, and list this test with its expected outcome. Optionally add one page to the session with Carlito embedded under another family name so Word decides the case directly.

### S1. DECISION.json has no verdict, and D3 to D7 have no pass or fail

`decide()` (`session.py:158-200`) sets `D2_selected` even when the postflight has problems, the preflight had problems, D1 missed, or pages are missing. D3, D5, D6 and D7 only print numbers (`:171-174`, `:186-199`), D3 covers only `line` 240 stacks although the draft says every stack (line 161), and D6 and D7 hard-code today's rdocx values and a +38 unit shift instead of the selected rule. Pages whose body text is not found are skipped silently (`analyze.py:83-85`), so D2 can "pass" on fewer than the 80 pre-registered pages.

Fix: write one `verdict` field that is a selected rule only when there are no postflight or preflight problems, D1 holds, the decisive page count is exactly 80, no planned page is missing, and D3, D4 and D5 pass at their stated tolerances. Give each D a boolean. Compute D6 and D7 from the selected rule's units.

### S2. Word's embedded faces are not authenticated against the plan

`identify()` (`analyze.py:48-65`) falls back to the planned family when the embedded PostScript name or `hhea` is not in the inventory, and nothing refuses a page whose embedded face differs from the plan. Word for Mac substitutes silently rather than reporting a missing font, so the instruction "if Word reports a missing font, stop" cannot trigger. The postflight also never checks that `PREFLIGHT.json` had no problems (`session.py:117`).

Fix: in the postflight, list as a problem every page identified by "family hint" or "unidentified", and every page whose embedded PostScript family differs from the planned face (except the declared second run of a mixed page). Refuse when `pre["problems"]` is not empty.

### S3. The expected pin list is a partial hand list

Line 274 names six candidates. A grep for Carlito requests finds many more tests that request Carlito on non-exact lines or embed Carlito bytes, for example in `crates/rdocx/src/document.rs` (the issue290 and fx306 tests), `crates/rdocx-layout/src/engine.rs` (issue290 singleton role edits, issue424 decorated clearance), `regression_test.rs` (issue423 page and pageref with a Carlito default, fx203 checkbox, fx201 watermark, `mixed_run_content_reopens_and_renders_in_source_order`), `rdocx-cli/tests/integration.rs` (`text_json_preserves_nested_paths_styles_numbering_and_run_formatting`) and the D3 test above. Many will not move because they compare advances or relative values, but the plan should derive the candidate set mechanically and leave only the attribution for the counterfactual run.

### S4. The Word shaping construction sites are not enumerated

The draft says Word run shaping sets the field and every other construction passes false. `engine.rs` has thirteen `TextSegment` literals (for example `:12764` list marker, `:12812`, `:13296` note reference marker, `:13447`, `:13742` multilingual, `:13814` superscript, `:13902`, `:13944`, `:14066` caret, `:14482`, `:24218`, `:40139`), plus `paginator.rs` (six) and `notes.rs` and `math.rs`. A list marker or a field result whose own run properties request Carlito is text Word draws in Carlito, and "a list marker with a generated font" (line 202) does not say which. The contract closure pass needs a disposition per site, with the multilingual base segment named explicitly.

### S5. Pre-register a fallback so a mixed result still answers the product question

The product outcome depends only on whether Word puts Carlito at 1950 or 1988 (line 114). If an exotic face, say Wide Latin, follows none of R0 to R5, D2 selects nothing and the session answers nothing. Add a pre-registered report of the consistent rule set per face and a Carlito-only decision (all Carlito and Calibri pages, both scopes), so the INT can decide the deterministic product change from the same session without a post-hoc rule.

### S6. The source break is carried by F-X321 but not ordered against it

The carrier is a Rust source break in `oxml-layout` (0.15.0, incubating), which F-X321 moves to 0.16.0. The F-X321 backlog entry lists only the F-X298 and F-X301 breaks. Dependency readiness should name F-X321 and require its break inventory and the final SemVer union to include this field, or F-X322 should depend on F-X321.

### S7. The final differential row has no defined comparison

The final row (line 269) runs "D1 to D7 with the implemented build", but D1 to D7 compare Word with candidate rules, and `analyze.py` has no rdocx-against-Word mode. Pre-register the comparison now: per decisive page, the rdocx first baseline against the Word first baseline within the A5 tolerance, plus D6 and D7 against the Word values.

### N1. Sign wording

Line 41 says 59.28, 101.28 and 143.04 "lie +0.017, -0.048 and +0.128 from 1988 units". Those are prediction minus Word. Word lies -0.017, +0.048 and -0.128 from the prediction. The later table (line 118) uses rdocx minus Word and is right.

### N2. C1 needs a changed helper

`synthetic_word_metric_font(codepages, typo)` (`font.rs:6558`) cannot take arbitrary `hhea`, Windows and typo values. Say that C1 extends it.

### N3. A3 has a thin margin

Under R1 the K1 prediction is 82.677734375. If Word 16.115 paints 82.80 again the residual is 0.122, inside 0.13 by 0.008, and most of it is Word's em rounding. Use the A5 tolerance in A3 and D7 for consistency.

### N4. Session hygiene

The preflight does not check that Word is not running (for example `pgrep -x "Microsoft Word"`) and does not record the default printer (`lpstat -d`), which "Best for printing" may consult. The instructions could add that the Save As sheet should be on "On My Mac", and that a "Grant File Access" sheet, if shown, is answered by granting the folder, which does not change output.

### N5. Local time stamped as UTC

`pdf_date` (`session.py:100-104`) parses `pdfinfo` output, which is local time, and stamps it UTC. Under `TZ=Asia/Kolkata` the same PDF prints `Mon Nov 9 05:24:16 2026 IST`. On this host the zone is Europe/London, which is GMT in November, so today's session is unaffected. `pdfinfo -isodates` removes the dependency.

### N6. Bytecode files in the manifest

`MANIFEST.sha256` lists three `__pycache__` files that any later run may rewrite. Run with `-B` or drop them from the manifest.

### N7. Physical file attribution

`identify()` returns the first inventory hit, so a Word Carlito page is attributed to the repository file even when Word used the installed or the Apple copy. Record every matching file, since their vertical tables are equal.

### N8. Small items

D5 scales by a literal 2048 (`session.py:187`) instead of the face's units per em. The K1 source has no `sectPr`, so Word lays it on A4 and rdocx on Letter. The first baseline is unaffected, but the draft table calls both "A4 default". State that the new field is not exposed to Python or WASM (neither binding mentions `TextSegment`).

## Rulings on the open questions

**Q-F322-1.** Approve replacing `("Carlito", 45.80)` with the Word 16.115 Carlito 48 pt first baseline, read from the first baseline per D1. Keep the Calibri row and its 0.13 tolerance unchanged, because that is the measurement the backlog constraint names. Reason: PR 225 measured only Calibri and Arial at 48 pt, and every substitute row of the test copies its Microsoft row. Annotate the Liberation Sans, Liberation Serif, Caladea and Liberation Mono rows as copies too. They do not move under any candidate, since those faces give equal values for all six rules. The INT should record that the "five Calibri and Carlito points" of the Q-S961-INT-31 withdrawal included one copied row.

**Q-F322-2.** Agree: stop at an INT question rather than widen a tolerance. But fix D1 first, otherwise the stop can be triggered by the estimator alone, and add the S5 fallback report so a stop still carries the Carlito answer.

**Q-F322-3.** Accept a `TextSegment` field as the carrier, only if D2 selects one of R1 to R5. Reason it is the smallest correct carrier: the request is already kept privately per inline item in `WordMultilingualStyle.requested_family` (`engine.rs:72-83`), but that map does not survive line breaking, and the paginator reflow (`paginator.rs:5138`) and detached measurement (`convert.rs:692`) call `restore_word_line_heights` on lines with no access to it. A second `FontId` per request would change PDF embedding. Record this reason in Rejected alternatives. Conditions: define its meaning for embedded faces and caller aliases (D3), reduce the two new `FontManager` methods to the minimum or mark them `#[doc(hidden)]` like their neighbours `resolve_font_for_metrics`, `record_font_contribution` and `copy_font_request_context`, and carry the break through F-X321 (S6).

**Q-F322-4.** Use an F-X290 dependency-prefix checkpoint so F-X322 can start, but transfer the K1 residual and the saved-line label 3 obligation of F-X290 A4 to F-X322 explicitly in the F-X290 plan and the backlog, as Q-S961-INT-35 already implies. Having F-X290 A4 consume F-X322's evidence at final acceptance keeps a cycle between the two final acceptances. A transfer removes it, and `design.md` requires a scope reduction to be an explicit, recorded decision.

**Q-F322-5.** Agree. Keep Stencil out of D2 and out of every A-ID, keep its pages measured and reported, and record PR 225's 1.0 em fact in HLD 08 as a known exception outside F-X322.

## Summary

The metric claims and the key 48 pt argument are correct, and the preflight is sound and harmless. The fixtures separate all six rules (every pair differs by 1.40 pt or more on some decisive page) and, together with D1, settle S-phys against S-req. The decision procedure as written would most likely refuse every rule on Word's 0.24 pt paint grid (D1), A10 contradicts the code and the draft's own pin list (D2), and embedded fonts are left undefined with a pinned test that breaks (D3).

Counts: 3 D, 7 S, 8 N.

Verdict: revise
