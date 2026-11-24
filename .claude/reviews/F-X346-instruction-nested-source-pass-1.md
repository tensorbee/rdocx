# F346 instruction-nested source review, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Reviewed Template's sealed instruction-nested implementation and three new tests. I contributed the earlier ownership proposal, but authored neither these source changes nor these tests. This pass assesses the concrete implementation, not an independent recertification of that proposal. Read ordinary source and packet metadata. No source or shared record was changed. No Cargo, tests, targets, helpers, controllers, scripts, process records, held trees or stopped experiment were accessed.

## Authentication

Authenticated manifest `714764c38dcfc1a82d592b3932f4bde74e0484eae19a48b56f040534620b1716` and all 29 listed members by bytes and SHA-256. Reconstructed all 12 directional destinations in memory, including the unchanged document images. The three 5,567-row rosters retain identical membership and modes, with only the text row changed. This is roster consistency, not a fresh hash of every inherited source file.

Directly authenticated the named Tree1 files against the fixed roster: text `d767277d`, document `b8c41608`, and core `621dfd82`. Diagnostic `66929d10` is the before image plus only the three new tests. Diagnostic and fixed complete test tails match. The protected 900,419-byte prior-test suffix retains SHA-256 `587d14d92ec81ae80313dac9c941f429762e30f5a613b9530060c1b4ab218cb8`. Text test attributes increase from 373 to 376. These checks corroborate the bounded custody statements in `.claude/scratch/F-X346-parser-positions-feasibility-20261122/lower-observer-instruction-source/HND.md:7` and `:9`.

## Assessment

The instruction-child join uses actual ownership. The parser records each batch at the same index as the moved Field, and materialization takes that Field before consuming the corresponding optional batch. A nested token discarded as the instruction name is not consumed or published. No equality, decoded-name identity or source search supplies ownership authority. See packet `text.fixed.rs:32232`, `:32253` and `:32090`.

The real instruction-parent branch moves the Field, summary and batch together. Completed fields and physical groups retain their batches through the existing grouping decisions. Publication occurs after the actual enclosing `runs.splice`, rather than merely after successful child construction. Declined groups consequently drop their owned observations. See packet `text.fixed.rs:16184` and `:16558`.

The new observer storage uses checked, fallible growth and preserves the first Pending state. Failure stops disposable observation growth without replacing an old parser Result. Result-region batches are explicitly marked unavailable instead of being reported as transported cached children. See packet `text.fixed.rs:15142`, `:16200`, and `HND.md:19`. The declared ancestor-row movement and simultaneous vectors remain real costs, as recorded in `COST-ACCOUNT.md:1`.

The three added tests check real parsed AST or actual fallback premises before checking observation rows. They retain ordinary-model comparison and distinguish two physical nested Fields with equal names. They are meaningful source controls, but their constructor, admission and fallback premises remain unexecuted. See packet `text.fixed.rs:32608`, `:32634`, `:32715`, and `HND.md:29`.

## Limits and disposition

No concrete defect, smell or nitpick found in this instruction-only source slice. Compilation, diagnostic failure, fixed success and allocator-failure production remain unobserved. Cached-result child transport, non-Run geometry and complete nested coverage remain open as disclosed in `HND.md:21`. This report grants no full B2, Source readiness, funding, cost bound or provider qualification.

Pass ended. No remediation performed.
