# F-X349 field-text correction pass 1

## Verdict

0 defects, 0 smells, 0 nitpicks in this focused source review.

The ordinary simple-field ingress correction and revised typed-cache expectation are consistent with the draft contract. This is not full F-X349 acceptance, design approval or independent execution evidence.

## Scope and observations

Read CLAUDE.md, .claude/WORKFLOW.md, the current F-X349 design plan, progress record, sprint status, prototype source pass 2 and the retained lower semantic test v2. The branch is sprint/s96.1. F-X349 remains pending in CURRENT_SPRINT.md and BACKLOG.md, with a draft plan. Existing unrelated working-tree changes were left untouched.

Compared the complete isolated text.rs with .claude/scratch/F-X349-current-api-20261120/simple-reader-before.rs. The production delta is confined to the existing empty-element special-character branch of simple_result_run_display. The other delta changes the regression table and its optional typed-cache assertion. The retained lower-semantic-test-v2.rs.txt matches that test body.

The correction uses the existing namespace-aware typed-special parser and handles exactly the four modeled Character variants. CarriageReturn retains its newline mapping. NoBreakHyphen, SoftHyphen and PositionalTab reuse the field-only helper, which returns U+2011, U+00AD and U+0009. Symbol results remain outside this branch. See /private/tmp/s961-f349-field-text-source1/crates/rdocx-oxml/src/text.rs:12912, :8954, :9186 and :9550.

The explicit start/end branch is unchanged and continues skipping these special subtrees. Existing text, deleted text, tab and break handling is unchanged. The reader still builds display only, while its caller retains parsed physical runs and source metadata separately. There is no new source rewrite, parser pass or ordinary Run text substitution. See /private/tmp/s961-f349-field-text-source1/crates/rdocx-oxml/src/text.rs:12872, :11959 and :12003.

The revised test distinguishes typed special payloads from plain literal U+2011 across simple and complex forms. Some for the three special payloads follows the typed-projection predicate. None for unformatted literal Text follows the existing optional cache contract, without weakening its exact scalar-text assertion. The test retains effective display, paragraph text, display segments, exact serialization, scalar replacement, original-object preservation and ordinary Run controls. See /private/tmp/s961-f349-field-text-source1/crates/rdocx-oxml/src/text.rs:7331, :26864 and :31845, and .claude/scratch/F-X349-current-api-20261120/lower-semantic-test-v2.rs.txt:18.

## Findings and limits

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

The eight table combinations provide focused coverage for this repair. They do not establish the full mixed-content, namespace, raw explicit-form, nested-owner, exporter, visibility, mutation or resource matrix promised by the broader plan. The unchanged explicit-form behavior was checked in source, not newly exercised. No builds, tests, candidate execution or process probes were performed in this review. Held worktrees were not accessed. Prior prototype review and reported runtime evidence retain their own scope and were not promoted to full acceptance.

Review ended after writing this report. No remediation was performed.
