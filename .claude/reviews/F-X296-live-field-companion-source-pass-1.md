# F-X296 live Field companion source review, pass 1

Actual independent reviewer Root. Author s96_parallel_readiness. Audit of FIELD_COMPANION.rs, not approval of the separately proposed reserve mechanism. No source edits, compiler, product parser or runtime.

Verdict: 1 defect, 0 smells, 0 nitpicks.

## D296-LF1, malformed quote does not establish false typed admission

/private/tmp/s961-f296-l-field-reserve-preparation-1/FIELD_COMPANION.rs:106 uses a PAGE instruction with an unclosed quoted operand and line107 requires story_simple_field_is_typed to return false. The actual existing parser does not refuse this instruction on that basis. In /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x296-codex/crates/rdocx-oxml/src/text.rs:11510 the header reads/classifies the instruction and retains Some syntax, :31194 extracts PAGE and retains argument tokens, and :11854 rejects only an empty name on this ordinary result-run route before the actual Field construction at :11885. The lexer's malformed-token annotation at :31382 is not a quote-balance admission gate here. story_simple_field_is_typed at :12724 therefore cannot supply the asserted false premise from an unclosed quote alone.

Use an actually declined nonempty simple-field subject, preserving actual reached dispatch and exact old/current owner/source comparisons. Do not alter the parser, relax the required false result or turn a preserved malformed instruction into a new product refusal. This is a source fixture contradiction, not an observed test failure. Keep true live Field and later malformed scanner-error coverage distinct.

## Other categories

Zero additional correctness, structure, privacy, custody or coverage findings. The live-root facts use actual parsed Field source owners and source replacements, compare each root to its own retained identity and preserve independent old/current semantics and complete sampled counters before work assertions. No next-ID allocation probe or cross-root ID normalization is introduced. The callback and reopened result checks remain actual future observations. Full setup admission, type checking and runtime are still required, including all control/revision forms.

The existing source_runs traversal at text.rs:18022 visits typed control and revision runs. The false empty-control and empty-simple short-circuit cases, matched later scanner error and unchanged source are kept separate. All4 packet members authenticate. No source prediction is promoted to actual dispatch, work, Field preservation or memory evidence. Reserve implementation remains outside this review and pending. End review and return control before normal remediation.
