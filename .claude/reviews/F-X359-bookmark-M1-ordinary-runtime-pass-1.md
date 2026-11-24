# F-X359 bookmark M1 ordinary runtime review, pass 1

Result: **0 defects, 0 suggestions, 0 nits**.

This independent review inspected retained source, patch correspondence, input inventories, compiler records, executable bytes, exact discovery and runtime logs. No compiler, test executable or source mutation was performed. The conclusion qualifies this completed M1 cycle only.

## Source and artifact correspondence

All 46 M1 manifest members and all 18 applicable bookmark-baseline members match their recorded hashes and sizes. The M1 manifest SHA-256 is `0449b8ef21a836d87fdd2009410a44ca41fa10a4cfe918348eb89e011854da9f`. Applying the reviewed final-return omission to the full before image reproduces the full variant image exactly, and its inverse reproduces the before image exactly. Field `1c9f5ee0` becomes `2af26e1b` solely through that omission. Current restored source matches all 5567 retained input hashes. Test and expected-result bytes are preserved. This agrees with the bounded phase account at `.claude/scratch/F-X359-ordinary-bookmark-M1-20261120/HANDOVER.md:3` and restoration inventory at `.claude/scratch/F-X359-ordinary-bookmark-M1-20261120/RESTORED-SOURCE-INPUTS.json:1`.

Both raw Cargo JSON streams end in successful build completion, contain no compiler diagnostics, and contain the exact two artifact records retained in their respective compile-result files. All four selected artifacts are nonfresh. Saved executable hashes match those records. The restored target executables also match their saved copies. Variant REG/LIB hashes begin `d1cd59f0`/`bac76a4b`, and restored REG/LIB hashes begin `efd44a8d`/`c9684556`. These are distinct actual phase artifacts, rather than reused variant binaries. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-M1-20261120/variant/compile-result.json:4`, `:44`, `:46`, `:85`, `:87` and `.claude/scratch/F-X359-ordinary-bookmark-M1-20261120/restored/compile-result.json:4`, `:44`, `:46`, `:85`, `:87`.

## Actual M1 semantic failures

Both exact variant selectors positively discover one test with discovery exit 0. Both bodies exit 101. The LIB failure is the intended lookup assertion, after the actual captured XML, typed current hyperlink, two physically ordered eligible pairs, shared owner and accepted-boundary premises. The reached assertion returns `None` against unchanged `Some((91, "FirstPhysical"))`. It precedes the later public rebuild assertions, so those later LIB assertions receive no variant runtime credit. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-M1-20261120/variant/discovery-1.stdout:3`, `.claude/scratch/F-X359-ordinary-bookmark-M1-20261120/variant/body-1.stderr:54` and `/private/tmp/s961-f359-ordinary-source1/crates/rdocx/src/field.rs:26703` through the assertion at line 26744.

The separate normal body reaches first admission with four entries and four allocations, then four successful reopened rebuild/save observations before its final accumulated semantic failure. I independently decoded the five retained observation frames and measured their actual main-XML UTF-8 bytes. First length is 2135. Repeat lengths are 2202, 2269, 2336 and 2403, giving cumulative deltas 67, 134, 201 and 268 and a measured increment of 67 each round. Each repeat reports one allocation and four entries, retains public `Omega`, and contains actual targets `_Toc5` through `_Toc8`. Parsing those saved XML values confirms marker-event counts 10, 12, 14 and 16, retention of original marker events, and matching hyperlink/PAGEREF targets. This is measured repeated-allocation evidence, not an assumed historical delta. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-M1-20261120/variant/body-2.stdout:3`, `:5`, `:7`, `:9`, `:11` and final assertion `.claude/scratch/F-X359-ordinary-bookmark-M1-20261120/variant/body-2.stderr:2`. The independent measurements agree with `.claude/scratch/F-X359-ordinary-bookmark-M1-20261120/RESULTS.json:54`.

## Desired baselines and exact restoration

The applicable unchanged-production packet records the normal stable reopened body, strict whole-paragraph body and original geometry control before variant installation. The separately reviewed four-fixture runtime supplies the current-link desired baseline. These remain baseline evidence, distinct from the M1 failures. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-baselines-20261120/HANDOVER.md:3`, `:5` and `.claude/reviews/F-X359-variation-fixtures-ordinary-runtime-pass-1.md:1`.

After exact restoration and its own successful compilation, all three exact discoveries report one test. The same LIB selector, same normal reopened selector and original geometry control each pass. The additional pre-M2 strictness selector also positively discovers and passes, reaching its whole-90/nonwhole-7 observations. Geometry is credited only on unchanged/restored production, with no neutrality claim under M1. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-M1-20261120/restored/body-1.stdout:6`, `.claude/scratch/F-X359-ordinary-bookmark-M1-20261120/restored/body-2.stdout:14`, `.claude/scratch/F-X359-ordinary-bookmark-M1-20261120/restored/body-3.stdout:45` and `.claude/scratch/F-X359-ordinary-bookmark-M1-20261120/restored/pre-M2-body.stdout:3` and `:6`. Recorded actual exits and distinct terminals agree at `.claude/scratch/F-X359-ordinary-bookmark-M1-20261120/RESULTS.json:27` and `:111`.

The disclosed assembler syntax correction is metadata preparation feedback before execution, not a semantic failure or a changed test generation. Its disposition is explicit at `.claude/scratch/F-X359-ordinary-bookmark-M1-20261120/preseal-assembler-correction.json:3`. No additional semantic rerun is inferred from it.

## Findings and disposition

- Defects: 0.
- Suggestions: 0.
- Nits: 0.

The packet supports the intended M1 semantic kill and exact restored-source runtime recovery. It does not establish M2/M3 kills, source/resource/performance qualification, full-feature acceptance or completion of remaining formal gates.

## Reviewer-owned category clarification

The original wording above is preserved. I explicitly assessed smells within this bounded evidence review, including source/artifact provenance ambiguity, weak discovery or semantic-stage discrimination, unsupported geometry neutrality, and conclusions broader than the retained observations. No smells were found. I also assessed nitpicks and found none. This clarification labels the required categories directly rather than treating suggestions as a synonym for smells.

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

The factual conclusions and acceptance limits above remain unchanged. This clarification involved no source change or runtime execution.
