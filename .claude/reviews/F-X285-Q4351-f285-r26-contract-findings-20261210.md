# F-X285 round 26 contract review findings

Patch /private/tmp/claude-501/s/460090609288/scratchpad/f285-candidate-r26.patch, sha256 0f1bb277977f969a03922892472f151eafe98b5382fb3581d968bb13f709e439. It was applied with git apply to a fresh detached d83b30367 worktree, /private/tmp/s961-contract-r26, and is byte identical to git diff in /private/tmp/s961-f285-perf-1. The base worktree was /private/tmp/s961-contract-r26-base. Logs and probe outputs are in /private/tmp/claude-501/s/460090609288/scratchpad/r26c/. Both worktrees were removed at the end.

## Findings

### N1. Four limit claims still lack the whole-read exceptions

Round 26 says a grep of both plans finds every remaining claim qualified. These sentences state the limit as absolute. They use wording the listed phrases do not match.

- **.claude/plans/F-X285-design.md line 484, A285-16:** "A reply reads typed values only inside the parent's bounds." The row has no exception for footnote, endnote or comments parts, or for the full-read fallbacks.
  - Scenario: a body parent, and an unrelated comment whose content holds a VML text box with `w:sz w:val="x"`. The comments part is read whole, so the reply reads that value outside the parent's bounds and refuses, as at the base. The oracle's comments part placements pin this.
- **Line 485, A285-17:** "A reply lists paragraphs only for owners overlapping the range of the parent's markers ... in a source whose whole marker scan succeeds."
  - parent_marker_starts returns None for every footnote, endnote and comments source, so every owner of those sources is listed even when its marker scan succeeds.
  - Every owner of every source is also listed in the story_source_needs_complete_read fallback and the restored-bytes relist.
  - Scenario: a body parent and a footnote with a typed fault after its text. Every footnote owner is listed and read, and the reply refuses on both trees (r26c/base/fn.txt and r26c/cand/fn.txt, "fault after in note").
- **Line 176, A285-8, and line 180:** "Unrelated recursive header, footer and main body text box paragraphs outside the parent's bounds are not read." Both lines name the note and comments parts but leave out the full-read fallbacks. HLD 12 adds "except in the full-read fallbacks" to the same sentence.
  - Scenario: any story part declares `xmlns:q="urn:&#120;"`. story_source_needs_complete_read sends the reply to the complete read, and the unrelated recursive header paragraph is read.
- **.claude/plans/F-X268-design.md line 1004, rule 3, which round 26 edited:** "A reply does not read the typed values, namespace closures or structural items of header, footer and main body paragraphs outside its parent's reach and bounds."
  - The structural item part is wrong for the parent's own owner. In code, `reach` is the first to last parent marker. story_range_paragraph_sources passes every owner that overlaps it to story_range_paragraph_spans. That function runs scan_story_items_with_scope over the whole owner, so it scans the items of the paragraphs before the first marker and after the last.
  - Scenario: a header parent with an unrelated paragraph before it in the same header owner. That paragraph is outside the reach and the bounds, but its items are scanned.
  - The Decisions "Q4351 scope" row, A285-17, plan line 623 and HLD 10:5 all state this correctly: the structural scan is limited to the overlapping owners, not to the bounds.

Fix:
- A285-16, A285-8 and line 180: add "in header, footer and main body sources, outside the full-read fallbacks", as F-X268 line 769 and HLD 12 do.
- A285-17: add that footnote, endnote and comments sources and the fallbacks list every owner.
- F-X268 line 1004: drop "or structural items", or say that structural items are skipped only for owners that do not overlap the marker range.

### Nit 1. A CHANGELOG sentence reads as unconditional success for the comparison replay

CHANGELOG.md line 520 says: "A comparison whose edited document adds a reply now replays it beside such a paragraph."

The next sentences say the replay succeeds only when `ignored_stories` names the holding story, and that otherwise it still refuses, with a changed first error in two cases (A285-33). A reader who stops at that sentence takes the default options comparison to succeed now. It still refuses.

Fix: say "now replays it through the same relaxed read", or fold the sentence into the next one.

### Nit 2. The review record cites a blank plan line

Round 26 item 3 in f285-amendment-r26.md says: "Plan line 616 says the call affects cache hits, not values."

Line 616 of .claude/plans/F-X285-design.md is blank. That sentence and the test name are on line 617.

## Checks that passed

1. **Named tests.** They ran with --exact on the candidate, and all passed (r26c/named-cand.log, r26c/oxml-lib.log).
   - The oracle printed "419 inputs opened, 120 matched saved replies, 88 of them told apart by their reads, 32 parent read fallbacks, 36 relaxed replies", the same as the record.
   - These tests also passed: the compare test, the nested-flow test, A285-37, A285-38, A285-21, and the three round 26 tests (the skip test, the listing skip test and the hint test).
   - A285-36 and the whole rdocx-oxml library suite passed, 1543 tests.
2. **Mutations.** r26c/mut.sh and r26c/mut2.sh ran on my copy. Each mutant was restored and checked with cmp, and the tree hash equals the patch hash before and after. Every mutant failed its pin:
   - **A285-36:** the uncounted contains (0 probes), LINEAR_ATTRIBUTES set to usize::MAX (199990000 probes), the local-name-only key, and my local-name-only hash-path variant.
   - **A285-38:** the inlined predicate (0 comparisons) and a call per marker (16016003).
   - **A285-18:**
     - The last-marker mutant fails with the "unmatched or reversed selected end" error.
     - The M1 last-span and D reach-dropped mutants fail. D also fails A285-37.
   - **A285-37:** the uncounted nesting check.
   - **A285-21:** the relist skipped.
   - **A285-33:** the parent ignored.
   - **A285-34:** the hook ignored, which fails the oracle.
   - **Round 26:**
     - all-ids, at the parent_marker_starts site: the skip test fails because the reply to the body parent refuses at comments.rs:8871.
     - reach-no-first and reach-no-last: the listing skip test fails, 1 cell paragraph against 0.
     - no-select: the hint test fails, 0 hits against 1.
3. **I1 to I4 probe.** The r24c probe was rerun on fresh base and candidate builds, with one round 26 test added (r26c/probe26.rs, output r26.txt).
   - All six earlier outputs are byte identical to r25c on both trees.
   - Across all 382 probe lines, base and candidate differ only in the reply column. Each changed reply is one of two kinds:
     - Base refuses with the typed error, and the candidate replies, saves, reopens natively and keeps the bytes (I3).
     - Both refuse with a different first error. This happens only where a malformed parent geometry and an outside fault coexist, which the I1 exception allows.
   - comment_anchor, snapshots, replace_text, try_replace, move, compare and save are identical everywhere (I4).
   - Round 26 probe results:
     - The CHANGELOG claim about block-level w:sdt body paragraphs holds. Inside and outside the range, both trees succeed with equal bytes.
     - Unbalanced field and `&bogus;` instrText paragraphs reply on both trees.
     - A typed fault before or after a header parent in its own owner, or in an unrelated header or footer, is relaxed with I3 holding.
     - A comment start of an undefined id in the header does not widen the bounds.
     - A second parent reference in the header still refuses, with the duplicate marker error.
4. **Consumer map.** It matches the code. The only non-test callers of the reply path are:
   - reply_to, reply_to_with_date and reply_to_with_initials
   - prepare_reply_candidate and staged_reply_with_initials
   - the CLI comment reply at commands.rs:1732
   - crossing_reply_additions in comparison.rs:2421, under compare and compare_with_options
   - Python reply_to and compare
   Every one of them is in the map and the CHANGELOG. Every candidate-section line citation lands on its definition, and the text.rs citations at 997, 1119 and 1182 are correct.
5. **Documents.**
   - The CHANGELOG ends with "No action is required."
   - The HLD 03 paragraphs wrap greedily at the file's 79 column convention.
   - The rewritten `reach` comment and the admit_story_xml doc are accurate.
   - The dated quick-xml correction is right: Cargo.lock pins quick-xml 0.41.0, whose SMALL_ATTRIBUTE_COUNT is 32.
   - A285-18, the round 24 and 25 entries, and plan lines 153 and 163 and F-X268 lines 769, 773 and 775 are now qualified.
   - The Q4351 scope row names the comments part.
   - Backlog Q4348 to 4354 match the plan, and Q4354 has no code change.
6. **Public API and SemVer.** The only new public item is `#[doc(hidden)] pub fn admit_story_xml`. README, examples, rdocx-cli and rdocx-wasm are unchanged.
7. **prose_check.** python3 scripts/prose_check.py reports 0 violations.

## Verdict

NOT CLEAN. Zero B, one N, two nits.
