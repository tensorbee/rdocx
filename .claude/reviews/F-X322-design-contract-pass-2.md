# F-X322 design contract pass 2

Independent design contract review of `F-X322-design.md` revision 2 (sha256 6f11889a88baafc41c3f738e67e5e365ad4bfb266717492ad325782d802cebb9), sprint S96.1, written 2026-11-13. No tracked file was edited, nothing was committed, Word was not launched and nothing was built. Every script ran with `-I -B` on an rsync copy in the reviewer scratchpad, never in the custody folder.

Classification as in pass 1: D must be fixed before approval, S should be fixed or explicitly accepted by the INT, N is a nitpick.

## What was checked

- `shasum -a 256 -c MANIFEST.sha256` verifies all 87 entries, and the draft hash matches. No `__pycache__` is present.
- Canonical is `5966c8a2`. Since the draft's pin `8af7366b` only the backlog, two tracker files and one plan changed, and the backlog anchors `:9115` (F-X290) and `:9470` (F-X322) still hold.
- `simulate.py` rerun reproduces `SIMULATION.json` byte for byte (sha256 5419f80f).
- `python3 -I -B session.py preflight` on the copy prints `preflight: READY` and exits 0. It records the default printer ("no system default destination") and the zone ("GMT +0000"). `pgrep -x` matches app names containing a space on this host (checked on "Microsoft Outlook"), so the Word-running check works.
- A postflight dry run on the copy, with today's rdocx PDFs standing in for Word, refuses with exactly the 97 numbered problems the draft reports. `decision.py` then names no rule, with the reasons it should.
- `compare.py` rerun on simulated Word against `rdocx-8af7366b` and `rdocx-cf-r1` reproduces `validation/COMPARE-VALIDATION.json`. Simulated R0 passes today (78 of 78) and fails the counterfactual (26 pages). Simulated R1 fails today (34 pages, label 3 -0.5112) and passes the counterfactual (78 of 78, K1 -0.1223, label 3 -0.0659).
- The counterfactual diff, `ATTRIBUTION.json`, the harness logs and the LibreOffice round-trip packages were read, and `resolve_font_inner` (`font.rs:2946` to `:3207`), `font_covering` (`:2849`), `canonicalize_layout_fonts` (`engine.rs:8849`) and the embedded-font test (`integration_test.rs:2296` to `:2418`) were read against them.

## Closure of pass 1

| Pass 1 | Status | Evidence |
|---|---|---|
| D1 | Closed for selection | Every check compares `first` with the em-aware tolerance. D2 selects exactly the true rule under every rounding model, including the twip models below. See D1 of this pass for the remaining gates |
| D2 | Closed | A14 and C9 now cover at-least and gridded lines, and the F-266c digest is attributed |
| D3 | Closed | Embedded bytes take the own split. The first PNG assertion of the embedded test passes under the rule (`ATTRIBUTION.json`) |
| S1 | Closed | One verdict, a boolean per check, 80 decisive pages enforced from the plan |
| S2 | Closed | 85 substitution problems in the dry run |
| S3 | Closed | 275 inventory candidates, seven attributed moves, all in the inventory, one pre-existing export failure |
| S4 | Closed by the new carrier | No construction site changes |
| S5 | Closed | `carlito_fallback` and `consistent_by_face` |
| S6 | Closed | No public type or signature changes |
| S7 | Closed | `compare.py` reproduced above |
| N1 to N8 | Closed | Each as the finding table says |

## Findings

### D1. The D3 and D5 pitch gates can refuse a clean session

The verdict needs D3 and D5, and both check `P_span` within `0.25 / (n - 1)` (`decision.py:39-44`). That tolerance assumes Word paints a continuous position rounded once at each end. The simulation's "nearest-em" model, which the plan calls "what 16.114.4 shows" (line 224), does not reproduce one of the three retained saved-line bodies. Under R1 it paints 59.28, 101.28 and 143.28, while Word 16.114.4 painted 59.28, 101.28 and **143.04** (the exact position 143.168 is 596.53 grid steps, and Word chose 596, not 597).

Models that do reproduce all three bodies and K1 quantize the line height first and then round the position to the grid. Truncating each line height to whole twips (838 twips, 41.90 pt) or to hundredths of a point (41.93 pt) both give 59.28, 101.28 and 143.04. Fed through the unchanged `analyze.py` and `decision.py` (reviewer scratchpad `variant.py`), these models leave D2 exact for every true rule, but:

| Model | D2 | D3 failures | Verdict |
|---|---|---|---|
| Line height truncated to twips | Exactly the true rule | 69 to 71 of 104 stacks | None, D3 and D5 false |
| Line height rounded to twips | Exactly the true rule | 29 to 36 of 104 | None, D3 false |
| Line height truncated to 0.01 pt | Exactly the true rule | 3 of 104 (none under R0) | None under R1 and R6 |

All candidate rules hold T, so D3 does not separate rules, yet as a gate it can throw away a session that D2 has already decided. When that happens the Carlito fallback then recommends R6 even though D2 named R1 uniquely (`decision.py:147-155`).

Fix, checked on the same models: widen the span tolerance by one twip per line, `0.25 / (n - 1) + 0.05`, in D3 and in D5's span part. With that change every model above, and the unrounded one, gives the verdict of the true rule (R4 still stops at D1, as pre-registered). A 38 unit change in a mixed line is 0.445 pt per line at 24 pt, so D5 still separates the rules. Also add a twip model to `simulate.py`, check each model against the retained K1 and saved-line values and label any that misses them as refuted, and let `carlito_fallback.recommended` repeat D2's rule when D2 alone was unique.

### S1. Caller bytes under a borrowed label take the own split

Approach step 2 and the scope table make caller bytes registered under the requested label own-face, whatever face the bytes are. Existing callers supply Carlito bytes under other names, for example `[("Calibri", carlito)]` in `crates/rdocx/src/document.rs:81279-81281` and `[("Wingdings", font), ("Calibri", font)]` with Carlito bytes in `crates/rdocx-py/tests/test_rendering_threads.py:2030-2031`. Under the draft, Calibri text drawn that way moves to 1988 units, 0.89 pt at 48 pt from Word's real Calibri. That is exactly the case the plan's own reason for S-req excludes ("a metric-compatible substitute shares the Windows metrics of the face it stands for, not its `hhea`").

The two kinds of supplied bytes differ. Word lays out document-embedded bytes itself, so embedded fonts should take the own split unconditionally, as now. A caller label is rdocx-only, and the face's own names already say whether it is the face requested. Recommend: caller bytes (`caller_families`, `caller_aliases`) are own-face only when the label matches the face's family names 1, 16 or 21 (the existing `physical_requested_family_matches`, `font.rs:2568`). Embedded bytes stay own-face. Add a caller row labelled "Calibri" with Carlito bytes to C3 and A8. If the INT keeps the draft rule, the plan should say that `to_pdf_with_fonts(("Calibri", carlito))` differs from Word by 38 units and name the test that pins it. The Python suites were not in the counterfactual, so this route is still unattributed there.

### N1. The coverage fallback row is not always true

The scope table says a coverage fallback face "is resolved by its own family name, so it takes the rule on its own tables" (line 109). `font_covering` (`font.rs:2849-2916`) tries `BROAD_COVERAGE_FAMILIES` first. In deterministic mode names such as "Noto Sans CJK SC" are absent, `resolve_font` falls through the generic list to Carlito, and that `FontId` is not own-face. Latin text rescued that way keeps the Windows split. The result is deterministic and harmless, but the row should say that a fallback takes the split of the `FontId` it was resolved through.

### N2. Small items

The preflight runs `lpstat -d` twice (`session.py:86`). The postflight rechecks `SCRIPTS`, which omits `session.py` and `FIXTURES.json` while `SESSION_PINS.json` pins both. That is harmless because the preflight checks the pins and the fixtures are hashed separately.

## The `own_face` carrier

The carrier is sound for every route pass 1 named, apart from S1:

- **Requested by name.** `query_family(family_name)` reaches caller families, embedded aliases and the database by that name, and the counterfactual sets `own_face` from that first lookup. Calibri in deterministic mode reaches Carlito only through `map_font_name`, after the flag is set false. The Calibri 48 pt row is unchanged in the attribution.
- **Byte-free explicit alias.** The alias lookup runs after `own_face` is fixed, so it stays false.
- **Embedded fonts.** `embedded_aliases` is inside `query_family`, so they are true, and the first PNG assertion of the embedded test passes.
- **Generic and metric fallbacks.** False.
- **The ceiling reuse** at `:3093` matches `own_face` in the counterfactual, covered by A16 and C10.
- **The resolution cache.** It is keyed per request key, and the flag is computed in the same call as the face choice, so the existing invalidation on alias or caller context changes covers it.
- **Reflow, detached measurement, mark and caret.** They all reach `word_line_metrics` with the `FontId` the run or mark resolved, so one request gets one split in every path.
- **Output canonicalization.** `canonicalize_layout_fonts` renumbers per `FontId` and merges nothing, so the flag cannot be lost after layout.
- **Harnesses.** The hash and golden harnesses are unchanged with the rule on and off.

## Rulings

**Q-F322-6.** Confirm the private `own_face` flag on `LoadedFont` as the carrier, on condition that S1 is resolved. It reaches every Word line consumer through the `FontId` already allocated per request key, adds no public type, field or method, needs no construction site change and leaves F-X321's break inventory alone. The public semantic change to `word_line_metrics` belongs in F-X321's release notes, as the draft says. Keep A16 and C10, because the ceiling reuse is the one place where two request keys share a `LoadedFont`.

**Q-F322-7.** Accept the recommended restatement. The kept round trip shows LibreOffice 26.2.5.2 dropping `word/fonts/font1.odttf`, the `w:embedRegular` and the `w:altName` "Carlito", so the reopened "Corpus Sans" is an absent family and is correctly a substitute. Compare the round trip with the same text requested as an absent family, keep the embedded-against-Carlito assertion unchanged, and assert the two losses in the test, so the expectation fails if LibreOffice starts keeping the embedding. Reject the alternative: a reopened document carries no state that names its last embedded face.

## Session package readiness

The package is ready to hand to the user in every respect except D1. The preflight is read-only apart from `word-16.115/PREFLIGHT.json` and passes on this machine. The user's steps cover the dialogs and are unchanged. The postflight authenticates Word, the fixtures, the scripts, the producer, the creation window, the page counts and every embedded face. The only risk left is D1, which can refuse a session whose D2 has already chosen the rule. It is a two-line tolerance change plus a simulation model, and it should land, with `SESSION_PINS.json` and `MANIFEST.sha256` refreshed, before the user runs the session.

Counts: 1 D, 1 S, 2 N.

Verdict: revise
