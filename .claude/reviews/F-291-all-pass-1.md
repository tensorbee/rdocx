# F-291, all aspects, pass 1

**Reviewed**: Working diff on `work/f-291-codex` at `6a900454a7505d3349de9a3f8e20c22409b9cb40`. Thirteen files, 2,489 insertions and 38 deletions. Diff SHA-256 `d7f15c2f55737d191ec86d2664692d8ee51c479eda1e5fe96dc7868c5674bc10`.

**Implementer**: Codex, F-291 worker.

**Reviewer**: Codex, independent `close_audit` session.

**Verdict**: 2 defects, 0 smells, 0 nitpicks.

## Defects

### D1, insertion silently moves a checked boundary inside an existing revision

`crates/rdocx/src/document.rs:60940`

The accepted-run inventory counts every run inside qualified `w:ins` or `w:moveTo` and attaches the wrapper to each run at lines 2199 through 2221. The writer maps every interior boundary to the wrapper start. In an actual in-memory Python probe, a qualified imported `w:ins` ID 7 held two separate runs, A and B. Inserting X at checked run index 1 returned `[8]` and yielded XAB, including after acceptance. The requested boundary yields AXB. Preserve the boundary and prior revision ownership, or refuse a boundary that cannot be represented. Cover a multi-run imported revision and a positive ordinary boundary.

### D2, a sibling cell content control splits accepted layout from explicit resolution

`crates/rdocx-layout/src/table.rs:122`

Layout includes wrapped cells in the inventory at lines 89 through 104 but skips projection of direct deletions on any row with a content control. Resolution recognizes the direct marker and projects surviving spans across the direct cells only at `crates/rdocx/src/revision.rs:8505` and `:8531`. In an actual in-memory fixed-grid PDF probe with widths 1100/1900/1900, the row contained direct LEFT, SDT-wrapped WRAPPED and direct marked REMOVED. The pending accepted PDF displayed all three at x=72/127/222 pt. Explicit acceptance removed REMOVED and moved WRAPPED from x=127 to x=222 pt because LEFT received the span across a surviving occupied column. Use a consistent physical participation rule across revision recognition, accepted projection and explicit resolution. Test the mixed row while retaining positive ordinary cases.

## Smells

Zero findings.

## Nitpicks

Zero findings.

## Acceptance evidence

- A291-1. The exact scoped Rust suite passed the named text and paragraph lifecycle case. A source-built Python exercise accepts and rejects Unicode scalar replacement and keeps ordinary writes ordinary when the settings flag is present. D1 shows the imported multi-run boundary is uncovered.
- A291-2. The exact scoped structural regression passed. The pinned Word base receipt covers keep/remove, leading and interior span transfer, and removal of an empty row or table. Its matched fixed-width middle case keeps columns 1100/1900/1900 and gives the first survivor width 3000 at span 2. The local RED and GREEN receipts and pending/resolved geometry tests cover ordinary owners. D2 shows why mixed owners need their own case. The worker acknowledged approved grid-preserving amendment `7f71969ab472a61996c0bc4cf5bf822df1d5b8b6`. Full-grid reshaping remains a separate user decision.
- A291-3. The exact scoped owner case passed. In a source-built Python invocation, a foreign row payload raised a value error with package bytes preserved, and the subsequent same-document payload succeeded. The Rust and Python routes and stubs expose the nine approved operations. Earlier failed Python collection and stale diagnostics do not qualify the installed runtime and typing gates.
- The exact run in `/private/tmp/rdocx-s99-f291/final-rust-scoped.log` passed all three cases. The Word base results are in `/private/tmp/rdocx-s99-word-terminal.rdXShb/native-cell-resolution-results.json`. Final library-authored Word, integrated, installed runtime and typing evidence remains due under the sprint gates.

## Not found

- Correctness and contract. No additional issue identified in reviewed ordinary-row controls, signed revision ID exhaustion, scalar boundaries or same-part relationship custody.
- Panics. No additional reachable panic identified in the reviewed indexing and grid-swapping paths. The selected authoring row is checked against a positive active grid before lookup.
- OOXML. No additional child-order issue identified in the qualified paragraph, row and cell property writes. Unqualified markers remain opaque along the examined paths.
- Tests. The exact scoped cases discriminate plain geometry and logical text. D1 and D2 require focused cases for their inputs.
- Structure. No additional unused abstraction identified.
- Hygiene. No untracked changes at the reviewed snapshot. The worker checkpoint and the two active temporary receipt directories support open verification and native gates. New repository tests keep their generated document bytes in memory.
