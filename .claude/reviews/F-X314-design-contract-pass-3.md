# F-X314, design contract, pass 3

**Reviewed**:
- Draft: `/private/tmp/s961-f314-design-1/F-X314-design.md`, revision 5, sha256 6f259491.
- Compared against `F-X314-design.rev4.md`, sha256 566cf6e1, with a full `diff` of the two.
- Probe log: `logs/p2d3-tab-fallback-x313fixed-be586de6.txt`.
- Source: canonical `sprint/s96.1` at 3a81fd2e, still HEAD.

**Reviewer**: independent design contract reviewer, pass 3, bounded to the revision 4 to 5 delta. I did not write the plan. No builds, no probes.

**Verdict**: approvable. Every pass 2 ID is closed. The diff touches only the hunks that answer pass 2, so nothing else changed or widened. There are 0 defects, 0 smells and 2 nitpicks. Neither nitpick blocks approval, but the implementer should apply N1 before running mutants.

## Pass 2 findings

| ID | Status | Evidence in revision 5 |
|---|---|---|
| P2-D1 | Closed | **`attribute_text`.** It now runs `let raw = std::str::from_utf8(&attribute.value)?;` before decoding, and the fallback returns `raw.to_owned()` (design lines 250-258). `rdocx-oxml` re-exports the `oxml-core` error (`crates/rdocx-oxml/src/lib.rs:33-35`). So `?` reaches `OxmlError::Utf8` through `#[from]` (`crates/oxml-core/src/error.rs:25-26`), which is today's class and message. That matches the predecessor log line "OXML parsing error: UTF-8 error: invalid utf-8 sequence of 1 bytes from index 1". |
| | | **`word_value_text`.** It checks UTF-8 first and maps the failure to `format!("invalid XML attribute value: {error}")`, which is today's text at `crates/rdocx/src/field.rs:14212-14213` (design line 281). |
| | | **New tests and mutants.** The A4 control expects `Err(OxmlError::Utf8(_))`. The new A9 closure function leg uses `x\xffy`, where the invalid byte sits at index 1, so the expected message is right. M17 and M18 each change the class or message these legs assert, so both are discriminated. |
| P2-D2 | Closed | A5 splits into a legacy-only theme (`R&amp;D`, `a&nbsp;b`) and a reference-only office default theme (minor `R&amp;D`) for the shared control (design line 465). The shared `decoded_attr` accepts `R&amp;D`, so the control can run. It stays RED on the predecessor (legacy `R&amp;D`, shared `R&D`). |
| P2-D3 | Closed | A3 and A4 add a fallback value `a&b<TAB>c`, using `w:name` and `w:rFonts w:cs` (design lines 463-464). The expected read is `a&b\tc` with the tab kept, the first write `a&amp;b&#9;c`, then stable. The predecessor log shows a raw read of `a&b\tc`, a first regeneration of `a&amp;b<TAB>c` and growth to `a&amp;amp;b<TAB>c`, so the leg is RED today. M16's normalizing variant would read `a&b c` and fail it (design line 580). |
| P2-N1 | Closed | Design line 281 now promises "the same class and prefix" and records the `a&b&c;` divergence. A9's `x&nbsp;y` text is identical on both paths. |
| P2-N2 | Closed | `:23905` is now marked as the test helper `issue289_simple`. The plan also correctly states that `field.rs:29680-29683` already chains the `\r`, `\n` and `\t` replacements (verified in source). Dropping them after `escape_word_attribute` changes no byte, because each replacement acts on a distinct character. My pass 2 note described only the `\r` replacement, and the plan's correction stands. |
| P2-N3 | Closed | `append_escaped_attribute` is `pub(crate)` (design line 311). Design line 317 lists all three crate-visible items in `rdocx-oxml`: `push_attribute_value`, `append_escaped_attribute` and `attribute_text`. |

## Scope check

The `diff` changes only these hunks:
- the revision header and history (lines 9, 17, 19-26)
- the new probe entry (line 43)
- `attribute_text` and its fallback notes (lines 250-265)
- the `word_value_text` paragraph (line 281)
- the visibility lines (311, 317)
- the S4 caller list (348-350)
- acceptance rows A3, A4, A5, A9 and A13
- test matrix row C9, the first test plan row, the mutant row count, M16 to M18, and the checklist mutant count

The changes add no public item, file, module or route. They change no HLD text, writer rule, consumer row or Q-ID answer. The only new test is `style_closure_reads_word_values_like_the_model` in the existing `field.rs` `mod tests`.

## Defects

None.

## Smells

None.

## Nitpicks

**N1.** The mutant row still runs each mutant "with the four Native commands" (design line 537). Revision 5 adds a fifth command, `cargo test -p rdocx --lib style_closure_reads_word_values` (design line 534). M18 fails only A9's closure function leg, which lives in that fifth command. If the implementer runs the four listed commands, M18 would wrongly look like a survivor. The row should say five commands.

**N2.** A9's closure function leg says that `word_value_attributes` and `word_value_edits` "return `T 1`" (design line 469). Only `word_value_attributes` returns values. `word_value_edits` returns source edits for a replacement map (`field.rs:7133-7176`). That leg should state its input, for example a map keyed `T 1`, and the expected edit span.

## Not completed

- No build, test, mutant or wheel run.
- Lines outside the revision 4 to 5 diff were not re-reviewed beyond pass 2.
