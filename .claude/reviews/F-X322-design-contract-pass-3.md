# F-X322 design contract pass 3

Independent design contract review of `F-X322-design.md` revision 3 (sha256 39c68780d9e6c63d7f19176f70c0364ed8c2adacea0ef85fb94d27a64088a13f), sprint S96.1, written 2026-11-13. No tracked file was edited, nothing was committed, Word was not launched (`pgrep` confirmed it was not running) and nothing was built. Every script ran with `-I -B` on an rsync copy in the reviewer scratchpad. No `/private/tmp/s961-f322-cp3-*` path was created.

Classification as before: D must be fixed before approval, S should be fixed or explicitly accepted by the INT, N is a nitpick.

## What was checked

- `MANIFEST.sha256` (73c78cf1) verifies all 99 entries. The draft, `SESSION_PINS.json` (873e752d) and `SIMULATION.json` (cd146c2e) hashes match the brief.
- Canonical is `d4bf89dd`. Since the pin `49e4c4ce` nothing under `crates` or `docs/hld` changed, and the backlog anchors `:9115` and `:9470` still hold.
- `simulate.py` rerun reproduces `SIMULATION.json` byte for byte. `analyze.py` is unchanged from revision 2. The `decision.py` change is the twip term in `span_ok` and the fallback that repeats D2.
- The preflight on the copy prints `preflight: READY` and creates `word-16.115/extras/`.
- The postflight dry run with today's rdocx PDFs as stand-ins gives the same 97 problems, with `RESULT.json` e7f2f627 and `DECISION.json` d987e88f.
- The extras were exercised through the real postflight in eight states (below). Further models were run through the unchanged `analyze.py` and `decision.py` (reviewer scratchpad `v3.py`).

## Closure of pass 2

| Pass 2 | Status | Evidence |
|---|---|---|
| D1 | Closed as stated | D3 and the span part of D5 allow one twip per line. Both surviving models select the true rule, the verdict is the true rule except R4, and the fallback repeats D2. All reproduced |
| S1 | Closed in the contract | Caller bytes count only under one of the face's own family names. Embedded bytes count unconditionally. A Calibri-labelled Carlito caller row is in C3 and A8. The claim-time attribution, including the Python suites, confirms it, as the checklist says |
| N1, N2 | Closed | The coverage fallback row is corrected. `lpstat` runs once, and the postflight rechecks `session.py`, `extras.py` and `FIXTURES.json` |
| Q-F322-6, Q-F322-7 | Recorded | As ruled on pass 2 |

The refutation logic is sound as far as it goes. A model is refuted only when none of R0 to R6 reproduces all four retained values exactly (1e-6). The K1 line takes the greater of the Carlito run and the Calibri mark, as Word's line does. The saved-line pitch quantizes only the proportional height and adds the 8 pt after exactly. Rechecked by hand: twip truncation gives 41.90 pt per line and 0.01 pt truncation 41.93 pt, and both paint 59.28, 101.28 and 143.04. Rounding to twips gives 143.28 and is correctly refuted.

## Findings

### D1. The model space leaves out a quantized first baseline, and one history-consistent model of that kind refuses every rule

Every model in `simulate.py` quantizes only the line height. The first baseline, `72 + A * em / upm`, goes to the grid unquantized. A Word that lays out in twips quantizes that ascent too. I added ascent quantizers (truncated to twips, rounded to twips, truncated to 0.01 pt), combined them with the line-height quantizers, and used the plan's own refutation test:

| Ascent | Line height | History | D2 for each true rule R0 to R6 |
|---|---|---|---|
| truncated to twips | truncated to 0.01 pt | **Reproduced by R1 to R6** | Empty for every rule. For R1, Carlito 20 pt misses by 0.214 against 0.208 and Carlito 36 pt by 0.145 against 0.13. The verdict names no rule. `carlito_fallback.recommended` is empty, and only the diagnostic `D2_one_step_consistent` names the true rule |
| rounded to twips | truncated to twips | Reproduced by R1 to R6 | Exactly the true rule |
| truncated to 0.01 pt | truncated to twips or to 0.01 pt | Reproduced by R1 to R6 | Exactly the true rule |
| truncated to twips | truncated to twips | Refuted (body 1 paints at 101.04) | Empty |

So a model the plan's own test leaves standing would stop the session with no pre-registered answer. Truncation of a twip-sized ascent adds up to 0.05 pt before the 0.12 pt grid rounding, which exceeds the 0.13 base tolerance. The final differential has the same exposure. `compare.py` and the A5 test use the same 0.13 base, so a correct rdocx could fail against such a Word.

Fix, checked on all fifteen ascent and line-height combinations and on all nine models of `simulate.py`: raise the base tolerance by one twip, `0.18 + abs(em - size) * A / size`, wherever a first baseline is compared. That covers `analyze.py` `BASE_TOL`, the D1, D4 and D7 literals in `decision.py`, `compare.py` and A2, A3 and A5. With 0.18, every unrefuted combination selects exactly the true rule and gives the true verdict, and R4 still stops at D1. Floor and ceiling, which the history refutes, still select nothing. The tightest pair, R3 against R6, separates by 0.49 pt (Candara at 72 pt), against a worst error of 0.17. Also add the ascent quantizers to `simulate.py`, so the `summary` covers them, then refresh `SESSION_PINS.json` and `MANIFEST.sha256`.

### S1. Three extras states crash the postflight before the F-X322 records are written

The extras never touch `problems`, `RESULT.json` or `DECISION.json` while `extras.postflight` returns. These states all left the 97 problems, `RESULT.json` (e7f2f627) and `DECISION.json` (d987e88f) unchanged:

- stand-in files
- a zero-byte docx with a garbage PDF
- a zip without `word/document.xml`
- a corrupted deflate member

Three states raise outside its `try` (`extras.py:131-133`, `session.py:223-224`):

- a directory where an output is expected (`IsADirectoryError`)
- an unreadable output (`PermissionError`)
- a missing `word-16.115/extras` folder (`FileNotFoundError` on writing `EXTRAS.json`)

The extras step runs after `RESULT.json` but before `SESSION.json` and `DECISION.json`, so in each case the F-X322 verdict is never written. A rerun recovers once the folder is fixed, but the design promises the extras cannot affect F-X322.

Fix: write `SESSION.json` and `DECISION.json` before the extras, then add the extras hash to `SESSION.json`. Wrap the whole extras step so that any exception becomes an `EXTRAS.json` note. Create `extras/` with `parents=True` before writing.

### S2. The F-X327 docx output can pass as saved by Word without being saved

`docx_facts` authenticates a saved docx by `docProps/app.xml` Application starting with "Microsoft" (`extras.py:144-145`). The F-X327 input `pd-even-setting-off-2page.docx` already says "Microsoft Macintosh Word", with `dcterms:modified` 2013-12-23. A copy of the input, or a Save As without the toggle, passes the check. The only remaining guard is the file's mtime, which a copy also sets.

Fix, so the record can serve as F-X327 A7 evidence:

- refuse an output whose sha256 equals its input fixture
- require `dcterms:modified` inside the session window, since Word sets it on save
- record both facts

### S3. Two steps of items 8 and 9 are easy to do wrong on a Mac

- **F9 may not update the field.** On a Mac keyboard whose top row sends media keys, F9 without fn does not reach Word and nothing updates. The PDF-less docx then records a stale field silently. Say "F9 (fn+F9 on a Mac keyboard), or Control-click and choose Update Field".
- **The section break is invisible by default.** Item 9 asks for a selection that includes the section break. Add "turn on Show formatting marks (Command-8) first".

Both are optional exports, but their records are the F-X329 A11 evidence.

### N1. Smaller items

- The extras' time check uses the file mtime, which copying or touching also sets. For the PDF the Quartz producer check covers it, and for the docx S2 does.
- Item 7 tells the user to switch the Save As format from PDF to Word Document. Item 8 follows a docx save, so its format is already right. Saying "File Format Word Document (.docx)" at item 7 is enough.

## User steps 7 to 9

The steps are safe for F-X322. Items 1 to 6 come first, every extra is a Save As to `word-16.115/extras/`, and no step saves over a fixture. The postflight rechecks every fixture hash, the extra fixtures included. Item 7's PDF is authenticated like the F-X322 PDFs by producer and window. The docx outputs are authenticated only weakly (S2), and two steps need the wording in S3.

## Package readiness

The F-X322 session package is ready except for D1. The preflight passes on this machine and refuses while Word is running. The postflight authenticates Word, the fixtures, every pinned input, the producers, the creation window, the page counts and every embedded face. The decision is pre-registered and simulated. Fixing D1 needs one constant changed in four places plus three simulation models, followed by refreshing the pins and the manifest. S1 to S3 touch only the optional extras and their wording. They should land in the same refresh, so the user receives one final package.

Counts: 1 D, 3 S, 1 N.

Verdict: revise
