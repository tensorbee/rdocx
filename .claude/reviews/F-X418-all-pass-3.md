# F-X418 corrective explicit TOC rebuild, all aspects, pass 3

Reviewed the working diff against cd8daa34e. The correction changes 26 lines in and 27 out in the field publisher, three in and one out in HLD 08, and 16 in and one out in the existing wrapper regression. Other changes to that test file belong to separate stories.

**Verdict** 0 defects, 0 smells, 0 nitpicks.

## Correctness and contract

At `crates/rdocx/src/field.rs:4175` the publisher finds each generated placeholder within its owning TOC result, requiring exactly one match. Token generation at `crates/rdocx/src/field.rs:21106` already excludes source and generated collisions. The publisher retains those byte ranges in the staged source. Its private layout copy replaces them in descending offset order at `crates/rdocx/src/field.rs:4194`. This lets deterministic layout resolve each generated reference while preserving imported field displays elsewhere. The bookmark, displayed page, section and instruction checks remain in `crates/rdocx/src/field.rs:22144`. Final substitution uses the saved ranges in reverse order. Final parsing and reopen precede committing the candidate at `crates/rdocx/src/field.rs:4214`.

## Tests and OOXML

The existing collision case at `crates/rdocx/tests/regression_test.rs:13000` challenges replacements outside the generated result. The amended wrapper test at `crates/rdocx/tests/regression_test.rs:14305` exercises the saved page display and its actual matched bookmark. It separately empties the single stored display and requires exactly one positioned target-page field under the same wrapper. A second explicit rebuild must still find its entry. The saved TOC rendering contract is recorded in `docs/hld/08-rendering-spec.md:3712`.

The integrator reported 77 of 78 public tests before the wrapper test correction, the corrected wrapper test passing, three passing CLI regressions and the fixed public baseline. This review inspected that evidence and source. The original saved-cache and explicit-update paths remain independently exercised.

## Other aspects

Panics, structure and hygiene produced no findings. The saved offsets come from successful searches inside validated spans, and the layout and publication operations use separate in-memory vectors. The added wrapper checks create no on-disk output. The scoped diff adds no source or test file.
