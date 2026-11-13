# F-X322 design contract pass 4

Independent design contract review of `F-X322-design.md` revision 4 (sha256 11e126174d505b1b31285adb517ac275f332a514a34cd49f46575f8ac03bee6c), sprint S96.1, written 2026-11-13. No tracked file was edited, nothing was committed, Word was not launched and nothing was built. Every script ran with `-I -B` on an rsync copy in the reviewer scratchpad.

Classification as before: D must be fixed before approval, S should be fixed or explicitly accepted by the INT, N is a nitpick.

## What was checked

- `MANIFEST.sha256` (3dd35e8b) verifies all 126 entries. The draft, `SESSION_PINS.json` (7e26114a, pinning `d4bf89dd`) and `SIMULATION.json` (ac81e026) hashes match the brief. Canonical is `d4bf89dd`.
- `simulate.py` rerun reproduces `SIMULATION.json` byte for byte. 21 models, 8 unrefuted. Under every unrefuted model D2 selects exactly the true rule and the verdict is the true rule, with R4 stopped by D1 alone. The fallback repeats the true rule, and every refuted model selects nothing or the true rule. The R3 against R6 gap is 0.4921875 pt.
- The eight surviving models include the history-consistent model pass 3 found (ascent truncated to twips, line height truncated to 0.01 pt), which now selects the true rule.
- Preflight on the scratch copy prints `preflight: READY`. The dry-run postflight with today's rdocx PDFs gives the same 97 problems.
- The script diffs against `rev3/` are exactly the changes the brief describes. The base tolerance is now 0.18 everywhere: `analyze.py`, `decision.py` (D1, D4, D7 and the one-step diagnostic) and `compare.py`.

## Closure of pass 3

| Pass 3 | Status | Evidence |
|---|---|---|
| D1 | Closed | Base 0.18 in every first-baseline comparison. The ascent quantizers are in `simulate.py`, and the summary holds over all 8 unrefuted models |
| S1 | Closed | `SESSION.json` and `DECISION.json` are written before the extras. The extras step is wrapped, and the folder is created before writing. Reproduced below |
| S2 | Closed | An output equal to its input, or with `dcterms:modified` outside the window, gets a note and is not authenticated. Reproduced below |
| S3 | Closed | fn+F9 or Update Field, and Command-8 before the selection |
| N1 | Closed | Item 7 names "Word Document (.docx)" |

## Extras isolation, rerun through the real postflight

Ten states ran on one scratch copy with today's rdocx PDFs as the F-X322 stand-ins:

| State | Exit | F-X322 problems | `RESULT.json` | `DECISION.json` | `SESSION.json` | Extras notes |
|---|---|---:|---|---|---|---:|
| No extras | 1 | 97 | 3e75ddd8 | 7bc9f960 | written, with the extras hash | 0 |
| Stand-ins (a copied input, an rdocx PDF) | 1 | 97 | same | same | same | 6 |
| Zero-byte docx and a garbage PDF | 1 | 97 | same | same | same | 7 |
| A directory where an output is expected | 1 | 97 | same | same | same | 7 |
| An unreadable output | 1 | 97 | same | same | same | 7 |
| `word-16.115/extras` missing | 1 | 97 | same | same | same | 0, folder recreated |
| `extras/` read-only | 1 | 97 | same | same | same | recorded |
| `extras-fixtures/` missing | 1 | 97 | same | same | same | 11 |

Two further states used a tampered `extras.py`, one raising `SystemExit` and one raising `KeyboardInterrupt`. Neither is caught by `except Exception`. Even so, `RESULT.json`, `SESSION.json` and `DECISION.json` were already written, and the changed pinned script adds the expected 98th problem. No realistic extras outcome changes the F-X322 records or the problem count.

S2 was checked directly:

- The F-X327 input copied as its own output gets two notes ("byte-identical", and `dcterms:modified` 2013-12-23 "outside the session") and `authenticated: false`.
- A docx carrying a Word `app.xml` and a minute-truncated `dcterms:modified` one minute after the preflight is authenticated.

## The user steps, read as the user

The required part, items 1 to 6, is exact. Each names its source file and destination folder, the PDF format and "Best for printing", and closing with Don't Save. "Do not convert compatibility mode" and the dialog notes cover every Word prompt I know of on this path. Nothing in items 1 to 9 saves over a fixture, and the postflight rehashes every fixture, the extra ones included. Nothing in the optional items can reach the F-X322 records, as shown above.

### N1. The step 2 lead-in reads as applying to items 8 and 9

The lead-in says "for each file below" choose File Format PDF and "Best for printing". Items 8 and 9 then say "No PDF". A user who follows the lead-in first exports an extra PDF into `extras-fixtures/` by default. That is harmless, because only the docx fixtures there are hashed and extra files are ignored, but it adds a step. "For items 1 to 6" in the lead-in removes it.

### N2. Item 9's selection can be stated exactly

"Shift-click after `end of the copied range`" can land before the section break marker, which sits after that text in the same paragraph. The input's paragraphs are `before`, `item`, `end of the copied range` with the section break, and `after`. So "shift-click at the start of `after`" selects exactly `item` through the section break. A miss is not silent: `docx_facts` records each section's header references, so a W2 output without the copied break shows a section count different from the intended one.

### N3. `dcterms:modified` is minute-precise

Word writes `dcterms:modified` to the minute. An extras docx saved in the same clock minute as the preflight would be noted as outside the window. The step order makes that impossible in practice, because six exports come first. Comparing against the preflight time truncated to the minute would remove the edge.

## Package readiness

The package is ready to hand to the user:

- The preflight passes here and refuses while Word is running.
- The postflight authenticates Word, the fixtures, every pinned input, the producers, the creation window, the page counts and every embedded face.
- The decision is pre-registered and simulated, and holds under every history-consistent model found across four passes.
- The optional extras are isolated from the F-X322 outcome.

N1 to N3 are wording and edge refinements for the optional items only. They can be applied or left without affecting the session.

Counts: 0 D, 0 S, 3 N.

Verdict: approve
