# F-X349 Markdown composition pass 2

## Verdict and scope

0 defects, 0 smells, 0 nitpicks in the reviewed Q356 source-only successor. Pass 1 D1 is addressed in source by retaining hyperlink destinations until the final paragraph render. This is not execution evidence, full F-X349 acceptance or closure of the separately observed simple-field link loss.

Reviewed the complete delta from frozen /private/tmp/s961-f349-field-text-source1/crates/rdocx-html/src/markdown.rs, SHA-256 181e37e13b235678c783cad8da65e86e08518b6c1dd63149a074678e01b0e023, to .claude/scratch/F-X349-current-api-20261120/markdown-q356-proposal.rs.txt, independently confirmed SHA-256 8dae4acfe2a65ada25987ba891d58ac84c6bb6272595c6d8d239c3b878b9dcfa. Read markdown-q356-proposal-note.md and the complete q356-ordered-link-proposal.rs.txt fixture. The reviewer did not author the successor or fixture.

## Source assessment

The proposal removes field-local hyperlink rendering. collect_current_field returns structural segments for both ordered-owner and typed-run routes, and the only containing push_inline call remains in collect_paragraph_text. The final linked segment therefore sees the preceding output through the existing image-prefix guard. A plain `!` immediately before its hyperlink can be escaped there. A code `!` reaches the renderer as a code piece, so the repair does not blanket-escape its contents. See .claude/scratch/F-X349-current-api-20261120/markdown-q356-proposal.rs.txt:794, :904, :1126, :1336 and :1349.

The extracted current_pieces function retains the existing link-scope transition and empty-link boundary policy. Both normal and outer-code Field arms flush pending text before merging field segments, preserve the field entry boundary, restore the containing run's link scope and append an exit boundary. Unlinked field segments inherit the containing hyperlink, while explicit field destinations retain their own scope through link.or(in_link). The next item and the final raw-text flush explicitly select that containing scope again. See .claude/scratch/F-X349-current-api-20261120/markdown-q356-proposal.rs.txt:752, :1104, :1132, :1138, :1145, :1157, :1211, :1217 and :1239.

Marks, inherited properties and source-kind conversion remain on pieces until render_inline handles delimiters. The existing code-span joining and hard-boundary logic remains unchanged. Actual NoBreakHyphen still maps to ASCII hyphen in code, literal Text retains U+2011, and positional tabs and soft hyphens retain their existing handling. Paragraph accepted-view traversal, projected boundaries, safe relationship lookup and reference lookahead remain in the shared collector. Current prepared-owner authority, typed scalar comparison and original semantic fallback retain their prior policy. See .claude/scratch/F-X349-current-api-20261120/markdown-q356-proposal.rs.txt:812, :842, :1105, :1114, :1123, :1245, :1331 and :1346.

## Fixture and remaining evidence

The proposed discriminator requires an actual field, exact `!x` display, retained prior deletion, ordered owner, accepted hyperlink, actual rId1 and label x before export. Its relationship map then resolves that same rId1 and expects literal escaped exclamation followed by link syntax. Those preconditions make it stronger than an output-only fixture that could pass through scalar fallback or an absent link. Both simple and complex forms are present. See .claude/scratch/F-X349-current-api-20261120/q356-ordered-link-proposal.rs.txt:6, :22, :23, :26, :29, :33 and :37.

Root reports that frozen source freshly compiled with zero diagnostics and passed all three Native tests, including the full 4642 composition cases and exact seven-case guard. Root also reports an actual diagnostic where the complex ordered field emits image syntax, while the simple counterpart loses its link despite an ordered owner, a real relationship identifier and successful normalization. These are supplied observations, not executions performed by this reviewer. The simple observation remains a distinct pending diagnosis. This report does not infer that structural hyperlink propagation fixes that route or endorse a scalar-fallback explanation without tracing the actual observed input.

The successor has not been applied or compiled in this review. Fresh source-bound build evidence, the identical ordered-link discriminator with reached preconditions, code-exclamation and inherited/outside-field hyperlink controls, full unchanged composition expectations and the seven-case guard remain necessary. The broader current-owner, nested, mixed-format and final F-X349 matrix remains due.

## Counts and handback

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

Only read-only source, diff and hash inspection occurred. No candidate execution, build, test or process probe occurred. No held worktree was accessed. Only this review report was written. Review ended without applying or remediating source.
