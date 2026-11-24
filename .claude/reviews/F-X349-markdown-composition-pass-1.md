# F-X349 Markdown composition pass 1

## Verdict and scope

1 defect, 0 smells, 0 nitpicks. Q355 is not source-clean because the new field hyperlink path loses the existing image-prefix escape across adjacent accepted segments.

Independently reviewed the complete delta from .claude/scratch/F-X349-current-api-20261120/markdown-before-q355.rs to /private/tmp/s961-f349-field-text-source1/crates/rdocx-html/src/markdown.rs, SHA-256 181e37e13b235678c783cad8da65e86e08518b6c1dd63149a074678e01b0e023. Read the current F349 plan and markdown-q355-source-note.md, then inspected the surrounding collection and inline rendering code. The reviewer did not author this correction.

## Defects

### D1. A field hyperlink following literal exclamation becomes an image

At /private/tmp/s961-f349-field-text-source1/crates/rdocx-html/src/markdown.rs:1333, every linked segment is rendered into a fresh empty String before being appended as an unmarked piece. This loses the preceding accepted segment from the existing image-prefix guard at /private/tmp/s961-f349-field-text-source1/crates/rdocx-html/src/markdown.rs:895.

A concrete discriminator is an accepted ordered field result containing an unformatted text run `!`, immediately followed by a hyperlink whose label is `x` and whose relationship resolves to a safe URL. collect_paragraph_segments keeps those as separate plain and linked segments at /private/tmp/s961-f349-field-text-source1/crates/rdocx-html/src/markdown.rs:823. The correction leaves the first segment as a literal `!` piece and renders the second as `[x](url)` in isolation. The outer unlinked rendering then concatenates them as `![x](url)`, which denotes an image. Previously collect_paragraph_text rendered both field segments into the same output, allowing the linked segment to change the preceding `!` to `\!`. The ordinary escape function does not otherwise escape exclamation marks. See /private/tmp/s961-f349-field-text-source1/crates/rdocx-html/src/markdown.rs:1008 and :1335.

Preserve that cross-segment hyperlink guard while retaining marked field pieces, and add this ordered-owner discriminator to the affected regression coverage. The expected Markdown must preserve literal `!` followed by link text rather than publish an image. This is a source-derived failure, not a test executed by this reviewer.

## Other source assessment

The shared paragraph collector preserves the existing accepted-view traversal, projected boundaries, relationship allowlist and reference lookahead. Normal and outer-code Field arms now extend marked pieces instead of inserting an already rendered field string. This exposes actual marks and code boundaries to the enclosing render_inline logic, including its adjacent unmarked-code joining rule. See /private/tmp/s961-f349-field-text-source1/crates/rdocx-html/src/markdown.rs:786, :1116, :1192 and :1436.

The delta leaves inherited property composition, actual special-kind handling, prepared current-owner selection, scalar authority checks and original semantic fallback policy intact. No separate defect was found in those inspected paths. See /private/tmp/s961-f349-field-text-source1/crates/rdocx-html/src/markdown.rs:1093, :1110, :1237, :1314 and :1345.

## Counts and limits

- Defects: 1.
- Smells: 0.
- Nitpicks: 0.

This is a focused source review, not full F-X349 acceptance or design approval. No candidate code, build, test or process probe was executed. The reported 66 of 4642 failures were task context, not independently reproduced here. Full reader matrices and remaining plan obligations retain their existing status. Held worktrees were not accessed. Only this report was written.

Review ended after the report. No remediation was performed.
